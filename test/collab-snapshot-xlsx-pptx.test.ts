/**
 * XLSX and PPTX snapshots: a copy that joins a room from a snapshot (the document saved at some point of the history,
 * and the batches after it) is the copy of one that was there from the start. What an operation needs is in the
 * operation (the paragraphs a text edit writes, what an operation taken back had changed, the part of a picture), and
 * what the store keeps of a comment is what the file gives back.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Batch, Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { XOp } from '../src/collab/xlsx-ops'
import type { DocComment } from '../src/core/comments'
import type { PParaSpec, SlideModel, TextBody } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { stripFunctionPrefixes } from '../src/core/xlsx/formula'
import { ZipArchive } from '../src/core/zip'
import { baseOf, prepareOf, type Format } from './collab-fuzz-lib'
import { number, rec, xlsFile } from './xls-builder'
import { book, rows } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

type Copy = { client: DocumentClient; collab: Collab }

async function join(format: Format, hub: CollabHub, name: string, src: Blob, base = 0, latency = 1): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  await prepareOf(format, client)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => latency), room: 'r', user: { name }, base })
  for (let i = 0; i < 300 && collab.status !== 'live' && collab.status !== 'error'; i++) await sleep(5)
  expect(collab.status).toBe('live')
  return { client, collab }
}

async function settle(cs: Copy[]) {
  for (let i = 0; i < 400; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle: ' + cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''}`).join(', '))
}

/** the room's snapshot as a server takes it (from its snapshot before, when it has one), and the file to join it from */
async function snapshot(format: Format, hub: CollabHub, upload: Blob, last?: { snap: Snapshot; file: Blob }) {
  const server = await DocumentClient.open(last?.file ?? upload, { worker: false })
  await prepareOf(format, server)
  const snap = decode<Snapshot>(encode(await compact(server, { ...(last ? { from: last.snap } : {}), batches: hub.rooms.get('r')!.log })))
  const file = await server.call('save')
  server.destroy()
  expect(hub.snapshot('r', snap)).toBe(true)
  return { snap, file }
}

/** every part of the file a copy saves, as text */
async function parts(c: Copy): Promise<Record<string, string>> {
  const zip = await ZipArchive.open(new BlobSource(await c.client.call('save')))
  const out: Record<string, string> = {}
  for (const e of zip.list()) if (!e.name.endsWith('/')) out[e.name] = Buffer.from(await zip.bytes(e.name)).toString('latin1')
  return out
}

/** the copies hold one document: the hub would tell them apart by their fingerprints, and they save the same file */
async function same(cs: Copy[]) {
  const digests = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
  expect(new Set(digests).size).toBe(1)
  const files = await Promise.all(cs.map(parts))
  for (const f of files.slice(1)) expect(f).toEqual(files[0])
}

describe('pptx: a copy that joined from a snapshot', () => {
  const upload = () => baseOf('pptx')
  const shapeText = async (c: Copy, slide: number, sid: number) => (((await c.client.call('pptx.slide', slide)) as SlideModel).els.find((e) => e.t === 'shape' && e.sid === sid) as { text: TextBody }).text
  /** the text as a view takes it up: by reference to the paragraphs and runs the model names */
  const spec = (t: TextBody): PParaSpec[] => t.paras.map((p) => ({ k: p.k, runs: p.runs.map((r) => ({ text: r.text, ...(r.src ? { src: r.src } : {}) })) }))

  async function room() {
    const hub = new CollabHub()
    const file = await upload()
    const a = await join('pptx', hub, 'Ann', file)
    const b = await join('pptx', hub, 'Bob', file)
    return { hub, file, a, b }
  }

  test('writes what the others write of a text that was edited before the snapshot and is edited again', async () => {
    const { hub, file, a, b } = await room()
    // slide 1, shape 3: five paragraphs. Ann keeps the last two, the first of them made bold.
    const t0 = spec(await shapeText(a, 1, 3))
    await a.client.call('pptx.setText', 1, 3, [{ ...t0[3], runs: [{ ...t0[3].runs[0], set: { b: true } }] }, t0[4]])
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    // each edits it again from the model of their own copy
    for (const [c, word] of [[a, 'again'], [j, 'too']] as const) {
      const t = spec(await shapeText(c, 1, 3))
      await c.client.call('pptx.setText', 1, 3, [{ ...t[0], runs: [...t[0].runs, { text: ` ${word}`, src: t[0].runs[0].src, set: { i: true } }] }, ...t.slice(1)])
      await settle([a, b, j])
    }
    const now = await shapeText(b, 1, 3)
    expect(now.paras[0].runs.map((r) => [r.text, !!r.b, !!r.i])).toEqual([[t0[3].runs[0].text, true, false], [' again', true, true], [' too', true, true]])
    await same([a, b, j])
  })

  test('takes back, with the others, an edit made before the snapshot', async () => {
    const { hub, file, a, b } = await room()
    const before = spec(await shapeText(a, 0, 2))
    await a.client.call('pptx.setText', 0, 2, [{ ...before[0], runs: [{ ...before[0].runs[0], text: 'A new title' }] }])
    const box = ((await a.client.call('pptx.slide', 2)) as SlideModel).els.find((e) => e.top !== undefined)!
    await a.client.call('pptx.shapes', 2, [{ op: 'delete', top: box.top! }])
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    await a.client.call('pptx.undo', false)
    await a.client.call('pptx.undo', false)
    await settle([a, b, j])
    expect((await shapeText(j, 0, 2)).paras[0].runs[0].text).toBe(before[0].runs[0].text)
    expect(((await j.client.call('pptx.slide', 2)) as SlideModel).els.some((e) => e.top === box.top)).toBe(true)
    await same([a, b, j])
    // and makes it again with them
    await a.client.call('pptx.undo', true)
    await settle([a, b, j])
    expect((await shapeText(j, 0, 2)).paras[0].runs[0].text).toBe('A new title')
    await same([a, b, j])
  })

  test('shows a picture inserted after the snapshot whose image was sent before it', async () => {
    const { hub, file, a, b } = await room()
    const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (ch) => ch.charCodeAt(0))
    const rid = await a.client.call('pptx.image', 0, png.buffer.slice(0), 'png')
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    await a.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', box: { x: 20, y: 20, w: 40, h: 40 }, rid }])
    await settle([a, b, j])
    const pic = ((await j.client.call('pptx.slide', 0)) as SlideModel).els.find((e) => e.t === 'pic')
    expect(pic).toBeDefined()
    await same([a, b, j])
  })

  test('a slide copied while a picture is on its way to it: the copy is the slide as the room has it, in every copy', async () => {
    const hub = new CollabHub()
    const file = await upload()
    const a = await join('pptx', hub, 'Ann', file)
    // (Bob's line is slow: his picture reaches the hub after Ann's copy of the slide)
    const b = await join('pptx', hub, 'Bob', file, 0, 40)
    const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (ch) => ch.charCodeAt(0))
    // the bytes, then the shape: Bob's copy has the slide pointing at the picture before the others do
    const put = (async () => {
      const rid = await b.client.call('pptx.image', 0, png.buffer.slice(0), 'png')
      await b.client.call('pptx.shapes', 0, [{ op: 'insert', kind: 'image', box: { x: 20, y: 20, w: 40, h: 40 }, rid }])
    })()
    await sleep(10)
    await a.client.call('pptx.slides', { op: 'duplicate', index: 0 })
    await put
    await settle([a, b])
    expect(hub.rooms.get('r')!.log[0].user).toBe('Ann')
    await same([a, b])
    // the copy was made before the picture: it has none, and points at none
    const copy = a.client.info.pptx!.slides[1].path
    const rels = (await parts(b))[copy.replace(/([^/]+)$/, '_rels/$1.rels')]
    expect(rels).not.toContain('/image')
  })

  test('holds the comments the others hold, and writes them as they do', async () => {
    const { hub, file, a, b } = await room()
    const slide = a.client.info.pptx!.slides[0].path
    const cm = (n: number, name: string, extra: Partial<DocComment>): DocComment => ({ id: `{AAAAAAA${n}-AAAA-4AAA-8AAA-AAAAAAAAAAA${n}}`, author: { name }, time: `2026-12-01T10:0${n}:00.${n}17Z`, text: `note ${n}`, ...extra })
    const first = cm(5, 'Zed', { at: { slide, x: 120.4, y: 80.7 } })
    await a.client.call('comments.set', first.id, first)
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    // one made after it by somebody whose name sorts first, earlier on the clock; a reply; the first one resolved
    const second = cm(1, 'Ann', { at: { slide, x: 300, y: 40 } })
    await b.client.call('comments.set', second.id, second)
    const reply = cm(2, 'Joe', { parent: first.id })
    await j.client.call('comments.set', reply.id, reply)
    await a.client.call('comments.set', first.id, { ...first, done: true })
    await settle([a, b, j])
    expect((await j.client.direct('comments.list')).length).toBe(3)
    await same([a, b, j])
    // the comments gone, nothing of them is left in any of the files
    for (const id of [reply.id, second.id, first.id]) await b.client.call('comments.set', id, null)
    await settle([a, b, j])
    expect(Object.keys(await parts(j)).filter((n) => /comment|authors/i.test(n))).toEqual([])
    await same([a, b, j])
  })

  test('adds a picture the room already has without storing it a second time', async () => {
    const { hub, file, a, b } = await room()
    const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (ch) => ch.charCodeAt(0))
    const put = async (c: Copy, slide: number) => {
      const rid = await c.client.call('pptx.image', slide, png.buffer.slice(0), 'png')
      await c.client.call('pptx.shapes', slide, [{ op: 'insert', kind: 'image', box: { x: 20, y: 20, w: 40, h: 40 }, rid }])
    }
    await put(a, 0)
    await settle([a, b])
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    // the newcomer's file has the picture as a part of its own: the same one, sent again, is that part
    await put(j, 2)
    await settle([a, b, j])
    expect(Object.keys(await parts(j)).filter((n) => n.startsWith('ppt/media/image-')).length).toBe(1)
    await same([a, b, j])
  })

  test('a thread deleted while somebody answers it goes with the answer, whichever of the two the hub took first', async () => {
    const hub = new CollabHub()
    const file = await upload()
    const a = await join('pptx', hub, 'Ann', file)
    // (Bob's line is slow: what he does reaches the hub after what Ann does meanwhile)
    const b = await join('pptx', hub, 'Bob', file, 0, 40)
    const slide = a.client.info.pptx!.slides[0].path
    const root: DocComment = { id: '{B0B0B0B0-B0B0-4B0B-8B0B-B0B0B0B0B0B0}', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'a thread', at: { slide, x: 40, y: 40 } }
    const reply: DocComment = { id: '{B1B1B1B1-B1B1-4B1B-8B1B-B1B1B1B1B1B1}', parent: root.id, author: { name: 'Bob' }, time: '2026-12-01T10:05:00Z', text: 'an answer' }
    const ids = async (c: Copy) => (await c.client.direct('comments.list')).map((x) => x.id).sort()
    await a.client.call('comments.set', root.id, root)
    await settle([a, b])
    const answered = b.client.call('comments.set', reply.id, reply)
    await a.client.call('comments.set', root.id, null)
    await answered
    await settle([a, b])
    expect(hub.rooms.get('r')!.log.map((x) => x.user)).toEqual(['Ann', 'Ann', 'Bob'])
    expect([await ids(a), await ids(b)]).toEqual([[], []])
    await a.client.call('comments.set', root.id, root)
    await settle([a, b])
    const deleted = b.client.call('comments.set', root.id, null)
    await a.client.call('comments.set', reply.id, reply)
    await deleted
    await settle([a, b])
    expect([await ids(a), await ids(b)]).toEqual([[], []])
    await same([a, b])
    // the thread set again has no answer left from before, in the copies that were there and in one that joins now
    const s = await snapshot('pptx', hub, file)
    const j = await join('pptx', hub, 'Joe', s.file, s.snap.seq)
    await a.client.call('comments.set', root.id, root)
    await settle([a, b, j])
    expect([await ids(a), await ids(b), await ids(j)]).toEqual([[root.id], [root.id], [root.id]])
    await same([a, b, j])
  })
})

describe('xlsx: a copy that joined from a snapshot', () => {
  const upload = () => baseOf('xlsx')
  const cell = async (c: Copy, sheet: number, r: number, col: number) => (await c.client.call('xlsx.cell', sheet, r, col))?.value ?? ''

  async function room() {
    const hub = new CollabHub()
    const file = await upload()
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    return { hub, file, a, b }
  }

  test('takes back, with the others, what was done before the snapshot: cells, a format, a sort, a pane', async () => {
    const { hub, file, a, b } = await room()
    await a.client.call('xlsx.set', 0, [{ r: 1, c: 0, input: 'cherry' }, { r: 2, c: 1, input: '=B2*2' }])
    await a.client.call('xlsx.format', 0, { r0: 1, c0: 0, r1: 3, c1: 1 }, { b: true, numFmt: '0.00' })
    await a.client.call('xlsx.sheetOp', 1, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 2 }, col: 1, desc: true })
    await a.client.call('xlsx.sheetOp', 0, { op: 'freeze', rows: 1, cols: 1 })
    await settle([a, b])
    expect([await cell(b, 0, 1, 0), await cell(b, 1, 0, 0)]).toEqual(['cherry', 'w'])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    for (let i = 0; i < 4; i++) {
      await a.client.call('xlsx.undo')
      await settle([a, b, j])
      await same([a, b, j])
    }
    expect([await cell(j, 0, 1, 0), await cell(j, 0, 2, 1), await cell(j, 1, 0, 0)]).toEqual(['apple', '2', 'x'])
    // and makes it again with them
    for (let i = 0; i < 4; i++) await a.client.call('xlsx.redo')
    await settle([a, b, j])
    expect([await cell(j, 0, 1, 0), await cell(j, 1, 0, 0)]).toEqual(['cherry', 'w'])
    await same([a, b, j])
  })

  test('works out a criterion that is a formula for each record, as the others do', async () => {
    const hub = new CollabHub()
    const list = [['Apple', 20, 14], ['Pear', 12, 10], ['Cherry', 14, 9], ['Apple', 15, 10]]
    const file = await book({ sheets: [{ name: 'S', rows: rows([['Tree', 'Age', 'Yield', 'x'], ...list, [{ f: 'DSUM(A1:C5,"Yield",D1:D2)' }]]) }] })
    const [a, b] = [await join('xlsx', hub, 'Ann', file), await join('xlsx', hub, 'Bob', file)]
    await a.client.call('xlsx.set', 0, [{ r: 1, c: 3, input: '=B2>$E$1' }, { r: 0, c: 4, input: '13' }])
    await settle([a, b])
    expect([await cell(a, 0, 5, 0), await cell(b, 0, 5, 0)]).toEqual(['33', '33'])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    const all = async (sum: string) => {
      await settle([a, b, j])
      expect(await Promise.all([a, b, j].map((c) => cell(c, 0, 5, 0)))).toEqual([sum, sum, sum])
      await same([a, b, j])
    }
    await all('33')
    // a record, the cell the criterion reads, the criterion itself; and each of them taken back
    await j.client.call('xlsx.set', 0, [{ r: 2, c: 1, input: '30' }])
    await all('43')
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 4, input: '18' }])
    await all('24')
    await b.client.call('xlsx.set', 0, [{ r: 1, c: 3, input: '=AND(Age>18,B2<25)' }])
    await all('14')
    await b.client.call('xlsx.undo')
    await all('24')
    await a.client.call('xlsx.undo')
    await all('43')
  })

  test('counts the records of a list whose last rows were emptied, as the others do', async () => {
    const hub = new CollabHub()
    const file = await book({
      sheets: [
        { name: 'R', rows: rows([['Tree', { f: 'DSUM(Data!A:C,2,A1:A2)' }, { f: 'DCOUNT(Data!A1:C500,,A1:A2)' }], ['<>Apple']]) },
        { name: 'Data', rows: rows([['Tree', 'Age', 'Yield'], ['Pear', 1, 2]]) },
      ],
    })
    const [a, b] = [await join('xlsx', hub, 'Ann', file), await join('xlsx', hub, 'Bob', file)]
    const put = (c: Copy, r: number, tree: string, age: string, col = 0) => c.client.call('xlsx.set', 1, [{ r, c: col, input: tree }, { r, c: col + 1, input: age }])
    const all = async (cs: Copy[], sum: string, count: string) => {
      await settle(cs)
      for (const c of cs) expect([await cell(c, 0, 0, 1), await cell(c, 0, 0, 2)]).toEqual([sum, count])
      await same(cs)
    }
    await put(a, 9, 'Fig', '5')
    await all([a, b], '6', '9')
    await put(a, 9, '', '')
    await all([a, b], '1', '1')
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await put(b, 1, 'Plum', '5')
    await all([a, b, j], '5', '1')
    // a cell beside the list and below it is none of it, now or when the list changes next
    await put(j, 30, 'far', 'away', 7)
    await all([a, b, j], '5', '1')
    await put(a, 1, 'Quince', '7')
    await all([a, b, j], '7', '1')
    // (its Yield is still there)
    await put(j, 1, '', '')
    await all([a, b, j], '0', '1')
  })

  test('holds a formula as the others do, whose names a file writes in another way than they were typed', async () => {
    const typed = ['=XLOOKUP("k",A1:A3,B1:B3)', '=ifs(B1>1,"x",TRUE,"y")', '=LET(n,2,n*B1)', '=SEQUENCE(2)', '=@B1:B3', '=T[@Qty]*2', '=SUM(T[@[Qty]:[Unit price]])', '=SUM(B1:B3)']
    const hub = new CollabHub()
    const file = await book({
      sheets: [{ name: 'S', rows: rows([['Item', 'Qty', 'Unit price'], ['k', 3, 2], ['a', 1, 4]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
      parts: {
        'xl/tables/table1.xml': '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:C3"><tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Unit price"/></tableColumns></table>',
        'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
      },
    })
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    const shown = (c: Copy) => Promise.all(typed.map(async (_, i) => (await c.client.call('xlsx.cell', 0, 1, 5 + 2 * i))?.formula))
    for (const [i, input] of typed.entries()) await a.client.call('xlsx.set', 0, [{ r: 1, c: 5 + 2 * i, input }])
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    for (const c of [a, b, j]) expect(await shown(c)).toEqual(typed)
    for (const _ of typed) await a.client.call('xlsx.undo')
    await settle([a, b, j])
    // (the file Joe opened keeps the part that marks dynamic array formulas, with none left)
    expect(new Set(await Promise.all([a, b, j].map((c) => c.client.direct('collab.digest')))).size).toBe(1)
    expect(await shown(j)).toEqual(typed.map(() => undefined))
    // an undo of an older version says the formulas as they were typed
    const log = decode<Batch[]>(encode(hub.rooms.get('r')!.log))
    let told = 0
    for (const batch of log) for (const op of batch.ops as XOp[]) if (op.t === 'revert') for (const c of op.rec!.cells) if (c.nextF) {
      const f = stripFunctionPrefixes(c.nextF)
      if (f !== c.nextF) told++
      Object.assign(c, { nextF: f, next: ['=' + c.nextF, '=' + f].includes(String(c.next?.[1])) ? [c.next![0], '=' + f, c.next![2]] : c.next })
    }
    expect(told).toBe(typed.length - 1)
    const old = await DocumentClient.open(s.file, { worker: false })
    await compact(old, { from: s.snap, batches: log.slice(log.findIndex((x) => x.seq > s.snap.seq)) })
    expect(await shown({ client: old } as Copy)).toEqual(typed.map(() => undefined))
  })

  test('holds the rules on whole columns and rows that the file writes without their corners', async () => {
    const hub = new CollabHub()
    const tail =
      '<conditionalFormatting sqref="B:B"><cfRule type="cellIs" priority="1" operator="lessThan"><formula>5</formula></cfRule></conditionalFormatting>' +
      '<dataValidations count="2"><dataValidation type="list" sqref="C:C"><formula1>"S,M"</formula1></dataValidation><dataValidation type="whole" sqref="2:3 A9"><formula1>1</formula1></dataValidation></dataValidations>'
    const file = await book({ sheets: [{ name: 'S', rows: rows([[1, 2, 'S'], [3, 4, 'M']]), tail }] })
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 1, n: 1 })
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 2 })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    const kinds = (x: Copy) => Promise.all([[0, 3], [900, 3], [3, 8], [0, 2]].map(async ([r, c]) => (await x.client.call('xlsx.cell', 0, r, c))?.validation?.type))
    for (const x of [a, j]) expect(await kinds(x)).toEqual(['list', 'list', 'whole', undefined])
    await a.client.call('xlsx.undo')
    await settle([a, b, j])
    // (a list back in its place is saved as the file wrote it, `C:C`, by those who opened that file)
    expect(new Set(await Promise.all([a, b, j].map((c) => c.client.direct('collab.digest')))).size).toBe(1)
    for (const x of [a, j]) expect(await kinds(x)).toEqual([undefined, undefined, 'whole', 'list'])
  })

  test('holds the sheet a chart sheet of an .xls file opens as, with what was typed in it (#1547)', async () => {
    const hub = new CollabHub()
    const file = new Blob([xlsFile({ sheets: [{ name: 'Data', records: [number(0, 0, 7)] }, { name: 'Plot', type: 2, records: [rec(0x1002, new Array(16).fill(0))] }] })])
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    await a.client.call('xlsx.set', 1, [{ r: 40, c: 1, input: '=Data!A1*2' }])
    await a.client.call('xlsx.bookOp', { op: 'duplicate', index: 1 })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    await b.client.call('xlsx.set', 0, [{ r: 0, c: 0, input: '8' }])
    await j.client.call('xlsx.bookOp', { op: 'rename', index: 1, name: 'Chart' })
    await settle([a, b, j])
    expect(await Promise.all([a, b, j].map((c) => cell(c, 2, 40, 1)))).toEqual(['16', '16', '16'])
    await same([a, b, j])
  })

  test('holds the comments the others hold, and writes them as they do', async () => {
    const { hub, file, a, b } = await room()
    const [s1, s2] = a.client.info.xlsx!.sheets.map((x) => x.path)
    const cm = (n: number, name: string, extra: Partial<DocComment>): DocComment => ({ id: `{BBBBBBB${n}-BBBB-4BBB-8BBB-BBBBBBBBBBB${n}}`, author: { name }, time: `2026-12-01T10:0${n}:00.${n}17Z`, text: `note ${n}`, ...extra })
    // on the second sheet first: the file the newcomer opens has comment parts for that sheet only
    const first = cm(5, 'Zed', { at: { sheet: s2, r: 2, c: 1 } })
    await a.client.call('comments.set', first.id, first)
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    const second = cm(1, 'Ann', { at: { sheet: s1, r: 0, c: 0 }, text: 'ask @Zed', mentions: [{ name: 'Zed' }] })
    await b.client.call('comments.set', second.id, second)
    const third = cm(3, 'Joe', { at: { sheet: s2, r: 0, c: 0 } })
    await j.client.call('comments.set', third.id, third)
    const reply = cm(2, 'Joe', { parent: first.id })
    await j.client.call('comments.set', reply.id, reply)
    await settle([a, b, j])
    expect((await j.client.direct('comments.list')).length).toBe(4)
    await same([a, b, j])
    // rows deleted under a thread take it away; the last comments gone, nothing of them is left
    await a.client.call('xlsx.sheetOp', 1, { op: 'deleteRows', at: 2, n: 1 })
    await settle([a, b, j])
    await same([a, b, j])
    for (const id of [second.id, third.id]) await b.client.call('comments.set', id, null)
    await settle([a, b, j])
    expect(Object.keys(await parts(j)).filter((n) => /comment|person|vml/i.test(n))).toEqual([])
    await same([a, b, j])
  })

  test('takes back a change of the rules of some cells with the rules of its own file, not at the places the sender\'s file has them', async () => {
    const hub = new CollabHub()
    const dv = (sqref: string, list: string, title: string) => `<dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="${title}" sqref="${sqref}"><formula1>"${list}"</formula1></dataValidation>`
    const file = await book({
      sheets: [{ name: 'S', rows: rows([['a', 'b', 'c'], ['x', 'y', 'z'], ['x', 'y', 'z'], ['x', 'y', 'z']]), tail: `<dataValidations count="3">${dv('A2:A4', 'x,q', 'first')}${dv('B2:B4', 'y,q', 'second')}${dv('C2:C4', 'z,q', 'third')}</dataValidations>` }],
    })
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    // the first rule goes: in the file saved next, the second rule is the first
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 1, c0: 0, r1: 3, c1: 0 }, rule: null })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    // the third rule goes too (the newcomer's file still has its element, at the place the second has in the upload)
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 1, c0: 2, r1: 3, c1: 2 }, rule: null })
    // a rule put on one cell of the second, then taken back
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 2, c0: 1, r1: 2, c1: 1 }, rule: { values: ['k'] } })
    await settle([a, b, j])
    expect((await j.client.call('xlsx.cell', 0, 2, 1))?.validation?.values).toEqual(['k'])
    await a.client.call('xlsx.undo')
    await settle([a, b, j])
    await same([a, b, j])
    // the file each of them saves gives every cell the rule it had
    for (const c of [a, j]) {
      const re = await DocumentClient.open(await c.client.call('save'), { worker: false })
      await prepareOf('xlsx', re)
      // (the rules come after the rows in the sheet: read once the sheet is read to its end)
      for (let i = 0; i < 200 && !(await re.call('xlsx.cell', 0, 1, 1))?.validation; i++) await sleep(5)
      expect((await re.call('xlsx.cell', 0, 2, 1))?.validation?.values).toEqual(['y', 'q'])
      expect((await re.call('xlsx.cell', 0, 2, 2))?.validation).toBeUndefined()
      expect((await re.call('xlsx.cell', 0, 2, 0))?.validation).toBeUndefined()
      // (the cell of the second rule is written as the second rule: not as the element the sender's place names here)
      const xml = Buffer.from(await (await ZipArchive.open(new BlobSource(await c.client.call('save')))).bytes('xl/worksheets/sheet1.xml')).toString()
      expect(xml.match(/errorTitle="second"/g)?.length).toBe(2)
      expect(xml).not.toContain('errorTitle="first"')
      expect(xml).not.toContain('errorTitle="third"')
      re.destroy()
    }
  })

  test('takes back a change of a filter that has a criterion kept as its file has it, which its own file has at another place', async () => {
    const hub = new CollabHub()
    // a filter with a custom criterion on its third column (the kind that is kept as read)
    const file = await book({
      sheets: [{
        name: 'S',
        rows: rows([['k', 'n', 'm'], ['a', 1, 5], ['b', 2, 6], ['a', 3, 7], ['c', 4, 8]]),
        tail: '<autoFilter ref="A1:C5"><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="0"/></customFilters></filterColumn></autoFilter>',
      }],
    })
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    // a column goes in before it: in the file saved next the criterion is the fourth column's
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 1, n: 1 })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    // the values of the first column chosen, then that taken back
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 0, shown: ['a'] })
    await settle([a, b, j])
    await same([a, b, j])
    await a.client.call('xlsx.undo')
    await settle([a, b, j])
    await same([a, b, j])
    const xml = Buffer.from(await (await ZipArchive.open(new BlobSource(await j.client.call('save')))).bytes('xl/worksheets/sheet1.xml')).toString()
    expect(xml).toContain('<filterColumn colId="3"><customFilters><customFilter operator="greaterThan" val="0"/></customFilters></filterColumn>')
    expect(xml).not.toContain('<filters')
  })

  test('hides the rows a comparison of the file hides of computed numbers, as the others do', async () => {
    const hub = new CollabHub()
    const list: Parameters<typeof rows>[0] = [['Share', 'Kind'], [0.8, 1], [{ f: '0.7+0.1' }, 2], [{ f: '0.9-0.1' }, 2], [0.7, 2], [0.9, 2]]
    let xml = rows(list)
    for (const r of [3, 4, 5, 6]) xml = xml.replace(`<row r="${r}"`, `<row r="${r}" hidden="1"`)
    const filter = '<autoFilter ref="A1:B6"><filterColumn colId="0"><customFilters><customFilter operator="greaterThanOrEqual" val="0.8"/></customFilters></filterColumn><filterColumn colId="1"><filters><filter val="1"/></filters></filterColumn></autoFilter>'
    const file = await book({ sheets: [{ name: 'S', rows: xml, tail: filter }] })
    const [a, b] = [await join('xlsx', hub, 'Ann', file), await join('xlsx', hub, 'Bob', file)]
    const hidden = async (c: Copy) => [...(await parts(c))['xl/worksheets/sheet1.xml'].matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((m) => +m[1])
    await a.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 1, shown: null })
    await settle([a, b])
    expect([await hidden(a), await hidden(b)]).toEqual([[5], [5]])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await same([a, b, j])
    await j.client.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 1, shown: ['2'] })
    await settle([a, b, j])
    expect(await hidden(a)).toEqual([2, 5])
    await same([a, b, j])
    await j.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    await settle([a, b, j])
    expect(await hidden(j)).toEqual([3, 4, 5, 6])
    await same([a, b, j])
    await a.client.call('xlsx.redo')
    await settle([a, b, j])
    expect(await hidden(j)).toEqual([5])
    await same([a, b, j])
  })

  test('writes the drawing of a sheet\'s notes as the others do after the sheets changed places', async () => {
    const { hub, file, a, b } = await room()
    const sheet = a.client.info.xlsx!.sheets[0].path
    const cm: DocComment = { id: '{F0F0F0F0-F0F0-4F0F-8F0F-F0F0F0F0F0F0}', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'note', at: { sheet, r: 2, c: 1 } }
    await a.client.call('comments.set', cm.id, cm)
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    // the second sheet goes first, then a sheet is added before both: the sheet with the note is third in the list
    await b.client.call('xlsx.bookOp', { op: 'move', from: 1, to: 0 })
    await settle([a, b, j])
    await same([a, b, j])
    await j.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
    await a.client.call('xlsx.bookOp', { op: 'move', from: 2, to: 0 })
    await settle([a, b, j])
    await same([a, b, j])
    // (numbered by the sheet's part, sheet1.xml, wherever the sheet stands)
    expect((await parts(a))['xl/drawings/vmlDrawing1.vml']).toContain('<o:idmap v:ext="edit" data="1"/>')
    // a note on the copy of the other sheet, by the newcomer: its part is the third, its block too
    const copy = j.client.info.xlsx!.sheets.find((x) => / \(2\)$/.test(x.name))!
    const more: DocComment = { ...cm, id: '{F1F1F1F1-F1F1-4F1F-8F1F-F1F1F1F1F1F1}', at: { sheet: copy.path, r: 0, c: 0 } }
    await j.client.call('comments.set', more.id, more)
    await settle([a, b, j])
    await same([a, b, j])
    expect((await parts(b))['xl/drawings/vmlDrawing3.vml']).toContain('<o:idmap v:ext="edit" data="3"/>')
  })

  test('a reply set before its thread is not kept: the thread set later has none, for a copy that joined in between too', async () => {
    const { hub, file, a, b } = await room()
    const sheet = a.client.info.xlsx!.sheets[0].path
    const root: DocComment = { id: '{E0E0E0E0-E0E0-4E0E-8E0E-E0E0E0E0E0E0}', author: { name: 'Bob' }, time: '2026-12-01T10:05:00Z', text: 'a thread', at: { sheet, r: 3, c: 1 } }
    const reply: DocComment = { id: '{E1E1E1E1-E1E1-4E1E-8E1E-E1E1E1E1E1E1}', parent: root.id, author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'an answer to nothing' }
    await a.client.call('comments.set', reply.id, reply)
    await settle([a, b])
    expect(await b.client.direct('comments.list')).toEqual([])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await b.client.call('comments.set', root.id, root)
    await settle([a, b, j])
    for (const c of [a, b, j]) expect((await c.client.direct('comments.list')).map((x) => x.id)).toEqual([root.id])
    await same([a, b, j])
  })

  test('a thread deleted while somebody answers it goes with the answer, whichever of the two the hub took first', async () => {
    const hub = new CollabHub()
    const file = await upload()
    const a = await join('xlsx', hub, 'Ann', file)
    // (Bob's line is slow: what he does reaches the hub after what Ann does meanwhile)
    const b = await join('xlsx', hub, 'Bob', file, 0, 40)
    const sheet = a.client.info.xlsx!.sheets[0].path
    const root: DocComment = { id: '{E2E2E2E2-E2E2-4E2E-8E2E-E2E2E2E2E2E2}', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'a thread', at: { sheet, r: 3, c: 1 } }
    const reply: DocComment = { id: '{E3E3E3E3-E3E3-4E3E-8E3E-E3E3E3E3E3E3}', parent: root.id, author: { name: 'Bob' }, time: '2026-12-01T10:05:00Z', text: 'an answer' }
    const ids = async (c: Copy) => (await c.client.direct('comments.list')).map((x) => x.id).sort()
    const log = () => hub.rooms.get('r')!.log.map((x) => x.user)
    await a.client.call('comments.set', root.id, root)
    await settle([a, b])
    // Bob answers, Ann deletes the thread first: the answer has no thread, and is not kept
    const answered = b.client.call('comments.set', reply.id, reply)
    await a.client.call('comments.set', root.id, null)
    await answered
    await settle([a, b])
    expect(log()).toEqual(['Ann', 'Ann', 'Bob'])
    expect([await ids(a), await ids(b)]).toEqual([[], []])
    await same([a, b])
    // Bob deletes the thread, Ann answers it first: Bob's copy puts the thread back, takes the answer, deletes both
    await a.client.call('comments.set', root.id, root)
    await settle([a, b])
    const deleted = b.client.call('comments.set', root.id, null)
    await a.client.call('comments.set', reply.id, reply)
    await deleted
    await settle([a, b])
    expect(log().slice(3)).toEqual(['Ann', 'Ann', 'Bob'])
    expect([await ids(a), await ids(b)]).toEqual([[], []])
    await same([a, b])
    // the thread set again has no answer left from before, in the copies that were there and in one that joins now
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await a.client.call('comments.set', root.id, root)
    await settle([a, b, j])
    expect([await ids(a), await ids(b), await ids(j)]).toEqual([[root.id], [root.id], [root.id]])
    await same([a, b, j])
  })

  test('two edits made at once to two cells one formula reads: every copy writes the formula the same, one that joins later too', async () => {
    const hub = new CollabHub()
    // As Excel saves it: a third with 17 digits. D1 is the smaller of B1 and C1; D2 reads nothing that is edited.
    const cells =
      '<row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c><c r="B1"><v>0.33333333333333331</v></c><c r="C1"><v>5</v></c><c r="D1"><f>MIN(B1,C1)</f><v>0.33333333333333331</v></c></row>' +
      '<row r="2"><c r="B2"><v>0.10000000000000001</v></c><c r="D2"><f>B2+1</f><v>1.1000000000000001</v></c></row>'
    const file = await book({ sheets: [{ name: 'S', rows: cells }] })
    const a = await join('xlsx', hub, 'Ann', file)
    const b = await join('xlsx', hub, 'Bob', file)
    // Ann's makes D1 five, Bob's alone leaves it a third, and so do the two together: in Ann's copy the value changes
    // and changes back, in Bob's it never does
    await Promise.all([a.client.call('xlsx.set', 0, [{ r: 0, c: 1, input: '10' }]), b.client.call('xlsx.set', 0, [{ r: 0, c: 2, input: '0.3333333333333333' }])])
    await settle([a, b])
    // (neither had seen the other's)
    expect(hub.rooms.get('r')!.log.map((x) => x.base)).toEqual([0, 0])
    expect((await a.client.call('xlsx.cell', 0, 0, 3))?.value).toBe('0.3333333333333333')
    await same([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await j.client.call('xlsx.set', 0, [{ r: 0, c: 0, input: 'y' }])
    await settle([a, b, j])
    await same([a, b, j])
    // the formula that was computed again is written as this engine spells its value, the other stays as the file has it
    const xml = (await parts(j))['xl/worksheets/sheet1.xml']
    expect(xml).toContain('<c r="D1"><f>MIN(B1,C1)</f><v>0.3333333333333333</v></c>')
    expect(xml).toContain('<c r="D2"><f>B2+1</f><v>1.1000000000000001</v></c>')
  })

  test('a thread a sort moved does not come back onto a cell another thread took since', async () => {
    const { a, b } = await room()
    const sheet = a.client.info.xlsx!.sheets[1].path
    const cm = (n: number, r: number): DocComment => ({ id: `{DDDDDDD${n}-DDDD-4DDD-8DDD-DDDDDDDDDDD${n}}`, author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: `note ${n}`, at: { sheet, r, c: 0 } })
    await a.client.call('comments.set', cm(1, 1).id, cm(1, 1))
    // rows x, y, z, w by their numbers, the largest first: the row of the thread goes from the second place to the third
    await a.client.call('xlsx.sheetOp', 1, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 2 }, col: 1, desc: true })
    await settle([a, b])
    const at = async (c: Copy) => Object.fromEntries((await c.client.direct('comments.list')).map((x) => [x.text, x.parent ?? (x.at as { r: number }).r]))
    expect(await at(b)).toEqual({ 'note 1': 2 })
    await b.client.call('comments.set', cm(3, 1).id, cm(3, 1))
    await settle([a, b])
    await a.client.call('xlsx.undo')
    await settle([a, b])
    // Each goes back with the row it is on. (Two threads on one cell would be one thread and its answer once the file is
    // read again.)
    expect(await at(a)).toEqual({ 'note 1': 1, 'note 3': 2 })
    await same([a, b])
    const re = await DocumentClient.open(await a.client.call('save'), { worker: false })
    await prepareOf('xlsx', re)
    expect(await re.direct('collab.digest')).toBe(await a.client.direct('collab.digest'))
    re.destroy()
  })

  test('two threads set at once on one cell: the one the hub took first is the thread, the other answers it, everywhere', async () => {
    const { a, b } = await room()
    const sheet = a.client.info.xlsx!.sheets[0].path
    const cm = (n: number, name: string): DocComment => ({ id: `{CCCCCCC${n}-CCCC-4CCC-8CCC-CCCCCCCCCCC${n}}`, author: { name }, time: '2026-12-01T10:00:00Z', text: `note ${n}`, at: { sheet, r: 4, c: 2 } })
    // (neither has seen the other's when it sets its own)
    await Promise.all([a.client.call('comments.set', cm(1, 'Ann').id, cm(1, 'Ann')), b.client.call('comments.set', cm(2, 'Bob').id, cm(2, 'Bob'))])
    await settle([a, b])
    const list = await a.client.direct('comments.list')
    const root = list.find((c) => !c.parent)!
    expect(list.find((c) => c.parent)).toMatchObject({ parent: root.id })
    expect(list.filter((c) => !c.parent).length).toBe(1)
    await same([a, b])
  })

  test('lists the filters of two sheets in the order of their sheets, after the sheets changed places too', async () => {
    const { hub, file, a, b } = await room()
    await a.client.call('xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: 8, c1: 2 } })
    await b.client.call('xlsx.sheetOp', 1, { op: 'filter', range: { r0: 0, c0: 0, r1: 3, c1: 1 } })
    await settle([a, b])
    // (its file names the two filters; the others write them when they save)
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await b.client.call('xlsx.bookOp', { op: 'move', from: 0, to: 1 })
    await settle([a, b, j])
    await same([a, b, j])
    const names = [...(await parts(j))['xl/workbook.xml'].matchAll(/<definedName name="_xlnm\._FilterDatabase" localSheetId="(\d)"[^>]*>([^<!]+)!/g)].map((m) => [m[1], m[2]])
    expect(names).toEqual([['0', 'Lists'], ['1', 'Sales']])
  })

  test('writes the view of a sheet whose grid lines were hidden as the others do: a view made for it, a view it had', async () => {
    const { hub, file, a, b } = await room()
    // the second sheet has no view in the file: one is made for it, and read from the snapshot by the newcomer
    await a.client.call('xlsx.sheetOp', 1, { op: 'gridlines', show: false })
    await b.client.call('xlsx.sheetOp', 0, { op: 'freeze', rows: 1, cols: 1 })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    // columns put in: the sheet is written again, by the newcomer from the view its file has
    await b.client.call('xlsx.sheetOp', 1, { op: 'insertCols', at: 1, n: 1 })
    // grid lines hidden on a sheet whose view the newcomer's file has with a pane, and the others' file not at all
    await j.client.call('xlsx.sheetOp', 0, { op: 'gridlines', show: false })
    await settle([a, b, j])
    await same([a, b, j])
    const file2 = await parts(a)
    expect(file2['xl/worksheets/sheet2.xml']).toContain('<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>')
    expect(file2['xl/worksheets/sheet1.xml']).toMatch(/<sheetView showGridLines="0" workbookViewId="0"><pane /)
  })

  test('a sheet that was edited, then deleted: the workbook still asks to be calculated when opened, as the file saved in between does', async () => {
    const { hub, file, a, b } = await room()
    await a.client.call('xlsx.set', 0, [{ r: 20, c: 0, input: '7' }])
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await j.client.call('xlsx.bookOp', { op: 'delete', index: 0 })
    await settle([a, b, j])
    await same([a, b, j])
    expect((await parts(a))['xl/workbook.xml']).toContain('fullCalcOnLoad="1"')
  })

  test('a cell with no format in a row that has one has none in every copy, when its row and it were formatted and taken back', async () => {
    const { a, b } = await room()
    const [row, h2] = [{ r0: 1, c0: 0, r1: 1, c1: 16383 }, { r0: 1, c0: 7, r1: 1, c1: 7 }]
    const fills = async () => Promise.all([a, b].map(async (c) => (await c.client.call('xlsx.formatOf', 0, h2)).fill))
    await a.client.call('xlsx.format', 0, row, { fill: '#ffff00' })
    await a.client.call('xlsx.format', 0, h2, { clear: true })
    await settle([a, b])
    expect(await fills()).toEqual([null, null])
    await a.client.call('xlsx.format', 0, row, { clear: true })
    await a.client.call('xlsx.format', 0, h2, { fill: '#ff0000' })
    await a.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    await settle([a, b])
    expect(await fills()).toEqual([null, null])
    for (const c of [a, b]) c.client.destroy()
  })

  test('an empty cell that said it has no format goes with the format of its row, and comes back with it, for who joined in between too', async () => {
    const { hub, file, a, b } = await room()
    const [row, h2] = [{ r0: 1, c0: 0, r1: 1, c1: 16383 }, { r0: 1, c0: 7, r1: 1, c1: 7 }]
    await a.client.call('xlsx.format', 0, row, { fill: '#ffff00' })
    await a.client.call('xlsx.format', 0, h2, { clear: true })
    await a.client.call('xlsx.format', 0, row, { clear: true })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    // (a column put in: every row is written from the model)
    await b.client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 9, n: 1 })
    await settle([a, b, j])
    await same([a, b, j])
    await b.client.call('xlsx.undo')
    await a.client.call('xlsx.undo')
    await settle([a, b, j])
    expect(await Promise.all([a, b, j].map(async (c) => (await c.client.call('xlsx.formatOf', 0, h2)).fill))).toEqual([null, null, null])
    await same([a, b, j])
    for (const c of [a, b, j]) c.client.destroy()
  })

  test('an empty cell sorted out of a row with a format is no cell where nothing has one: the next format of the row shows there for all', async () => {
    const { hub, file, a, b } = await room()
    const [row, h2] = [{ r0: 1, c0: 0, r1: 1, c1: 16383 }, { r0: 1, c0: 7, r1: 1, c1: 7 }]
    await a.client.call('xlsx.format', 0, row, { fill: '#ffff00' })
    await a.client.call('xlsx.format', 0, h2, { clear: true })
    await a.client.call('xlsx.set', 0, [{ r: 1, c: 6, input: '1' }, { r: 2, c: 6, input: '2' }])
    await a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 1, c0: 6, r1: 2, c1: 7 }, col: 6, desc: true })
    await settle([a, b])
    const s = await snapshot('xlsx', hub, file)
    const j = await join('xlsx', hub, 'Joe', s.file, s.snap.seq)
    await b.client.call('xlsx.format', 0, { ...row, r0: 2, r1: 2 }, { fill: '#ff0000' })
    await settle([a, b, j])
    const h3 = { ...h2, r0: 2, r1: 2 }
    expect(await Promise.all([a, b, j].map(async (c) => (await c.client.call('xlsx.formatOf', 0, h3)).fill))).toEqual(['#ff0000', '#ff0000', '#ff0000'])
    await same([a, b, j])
    for (const c of [a, b, j]) c.client.destroy()
  })

  test('a sheet copied while a formula typed here is taken back: the copy has the cell as the file has it', async () => {
    const hub = new CollabHub()
    const file = await upload()
    const a = await join('xlsx', hub, 'Ann', file)
    const c = await join('xlsx', hub, 'Cy', file)
    // (Bob's line is slow: what he types reaches the hub after the others' edits, which reach him one at a time)
    const b = await join('xlsx', hub, 'Bob', file, 0, 40)
    // Bob types into the first sheet a formula that reads the second; meanwhile Ann changes a cell of the second, and
    // Cy copies the first. Bob's copy computes his formula again with Ann's edit, then takes the formula back to put
    // Cy's copy of the sheet before it: the cell that is copied is the text the file has, spelled as the file has it.
    const typed = b.client.call('xlsx.set', 0, [{ r: 6, c: 4, input: "=SUM('Lists'!A1:B4)+E6" }])
    await a.client.call('xlsx.set', 1, [{ r: 0, c: 1, input: 'y14' }])
    await c.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
    await typed
    await settle([a, b, c])
    // (Bob's is the last the hub took, and he had seen neither of the others')
    expect(hub.rooms.get('r')!.log.map((x) => x.user)).toEqual(['Ann', 'Cy', 'Bob'])
    expect(hub.rooms.get('r')!.log[2].base).toBe(0)
    await same([a, b, c])
    expect((await parts(b))['xl/worksheets/sheet3.xml']).toContain('<c r="E7" t="inlineStr"><is><t>f</t></is></c>')
  })
})

describe('operations from before they carried their content are applied by the copies that hold what they name', () => {
  test('xlsx: an operation taken back by its name alone', async () => {
    const c = await DocumentClient.open(await baseOf('xlsx'), { worker: false })
    await prepareOf('xlsx', c)
    const sheet = c.info.xlsx!.sheets[0].path
    await c.direct('collab.xlsx.apply', { t: 'set', id: '1.1.a', sheet, cells: [{ r: 1, c: 0, input: 'cherry' }] }, 'remote')
    expect((await c.call('xlsx.cell', 0, 1, 0))?.value).toBe('cherry')
    const { rec } = await c.direct('collab.xlsx.apply', { t: 'revert', id: '1.2.a', target: '1.1.a', which: 'prev' }, 'remote')
    expect(rec).not.toBeNull()
    expect((await c.call('xlsx.cell', 0, 1, 0))?.value).toBe('apple')
  })

  test('pptx: a text edit by reference, and taken back by its name alone', async () => {
    const c = await DocumentClient.open(await baseOf('pptx'), { worker: false })
    const slide = c.info.pptx!.slides[0].path
    const title = async () => (((await c.call('pptx.slide', 0)) as SlideModel).els.find((e) => e.t === 'shape' && e.sid === 2) as { text: TextBody }).text.paras[0].runs[0].text
    const was = await title()
    await c.direct('collab.pptx.apply', { t: 'text', id: '1.1.a', slide, sid: 2, paras: [{ k: 0, runs: [{ text: 'By reference', src: [0, 0] }] }] })
    expect(await title()).toBe('By reference')
    await c.direct('collab.pptx.apply', { t: 'revert', id: '1.2.a', target: '1.1.a', which: 'prev' })
    expect(await title()).toBe(was)
  })
})
