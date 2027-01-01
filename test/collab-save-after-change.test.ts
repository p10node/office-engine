/** In a room, what reads all of the document right after a change, without waiting for the change, has it: a file saved, its pages */
import { afterEach, describe, expect, setDefaultTimeout, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { OPS_REV } from '../src/collab/protocol'
import type { Adapter } from '../src/collab/session'
import { MemoryTransport } from '../src/collab/transport'
import type { UnsentStore } from '../src/collab/unsent'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { baseOf, prepareOf, type Format } from './collab-fuzz-lib'
import { wordDocx } from './comments-builder'
import { bareDocx, para, wordPart } from './docx-builder'
import { closeAll, room, settle } from './docx-copies'

setDefaultTimeout(30_000)

const open: { close(): void }[] = []
afterEach(() => {
  open.splice(0).forEach((x) => x.close())
  closeAll()
})

/** the parts of a saved file that hold `word` */
async function holding(file: Blob, word: string): Promise<string[]> {
  const zip = await ZipArchive.open(new BlobSource(file))
  const out: string[] = []
  for (const e of zip.list()) if (!e.name.endsWith('/') && Buffer.from(await zip.bytes(e.name)).includes(word)) out.push(e.name)
  return out
}

/** the answers of the engine come in a later task, as those of a worker do */
function later(client: DocumentClient, ms: (method: string) => number = () => 1) {
  const direct = client.direct.bind(client) as (...x: unknown[]) => Promise<unknown>
  client.direct = (async (...x: unknown[]) => {
    const answer = direct(...x)
    await answer.catch(() => {})
    await Bun.sleep(ms(x[0] as string))
    return answer
  }) as typeof client.direct
}

async function join(format: Format, delay = () => 2, hub = new CollabHub(), digestDelay?: number, keepUnsent?: UnsentStore, live = true) {
  const client = await DocumentClient.open(await baseOf(format), { worker: false })
  await prepareOf(format, client)
  const transport = new MemoryTransport(hub, delay)
  const collab = startCollab(client, { transport, room: 'r', user: { name: 'Ann' }, digestDelay, keepUnsent })
  open.push({ close: () => (collab.close(), client.destroy()) })
  for (let i = 0; live && i < 300 && collab.status !== 'live'; i++) await Bun.sleep(5)
  return { client, collab, transport }
}
const ID = '{CCCCCCC1-BBBB-4BBB-8BBB-CCCCCCCCCCC1}'
const note = { author: { name: 'Ann' }, time: '2026-12-01T10:00:00.000Z', text: 'zebra' }

describe('a save right after a change in a room', () => {
  test('of a workbook has the comment and the cells', async () => {
    const { client } = await join('xlsx')
    void client.call('comments.set', ID, { id: ID, ...note, at: { sheet: client.info.xlsx!.sheets[0].path, r: 1, c: 1 } })
    expect(await holding(await client.call('save'), 'zebra')).toContain('xl/threadedComments/threadedComment1.xml')
    void client.call('xlsx.set', 0, [{ r: 90, c: 1, input: 'giraffe' }])
    expect(await holding(await client.call('save'), 'giraffe')).toContain('xl/worksheets/sheet1.xml')
  })

  test('does not wait for the hub: rows it has to order first are in the file once they are answered', async () => {
    let slow = false
    const { client, collab } = await join('xlsx', () => (slow ? 1000 : 2))
    slow = true
    void client.call('xlsx.set', 0, [{ r: 90, c: 1, input: 'giraffe' }])
    let answered = false
    const rows = client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 5 }).then(() => (answered = true))
    const early = await client.call('save')
    expect([answered, collab.status]).toEqual([false, 'live'])
    expect(await holding(early, 'giraffe')).toContain('xl/worksheets/sheet1.xml')
    expect(await holding(early, '<c r="B96"')).toEqual([])
    // (nor is what is asked for after the save taken for what was before it)
    void client.call('xlsx.set', 0, [{ r: 91, c: 1, input: 'okapi' }])
    const between = client.call('save')
    const more = client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
    expect(await holding(await between, 'okapi')).toContain('xl/worksheets/sheet1.xml')
    await Promise.all([rows, more])
    expect(await holding(await client.call('save'), '<c r="B97"')).toContain('xl/worksheets/sheet1.xml')
  })

  test('of a presentation has the comment', async () => {
    const { client } = await join('pptx')
    const slides = client.info.pptx!.slides
    void client.call('comments.set', ID, { id: ID, ...note, at: { slide: slides[0].path, x: 0.2, y: 0.2 } })
    expect(await holding(await client.call('save'), 'zebra')).toHaveLength(1)
  })

  test('of a document has the comment', async () => {
    const { copies } = await room(await wordDocx(), ['Ann'])
    const { client } = copies[0]
    const [c] = await client.call('comments.list')
    void client.call('comments.set', c.id, { ...c, text: 'zebra' })
    expect(await holding(await client.call('save'), 'zebra')).toEqual(['word/comments.xml'])
  })

  test('is made without the hub, and after a change that was refused', async () => {
    const { client, collab, transport } = await join('xlsx')
    const refused = client.call('xlsx.bookOp', { op: 'rename', index: 0, name: 'a/b' }).then(() => 'made', () => 'refused')
    expect((await client.call('save')).size).toBeGreaterThan(0)
    expect(await refused).toBe('refused')
    // the connection goes while rows wait for the hub to order them
    void client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 5 }).catch(() => {})
    const during = client.call('save')
    transport.drop()
    expect((await during).size).toBeGreaterThan(0)
    expect(collab.status).toBe('offline')
    void client.call('xlsx.set', 0, [{ r: 90, c: 1, input: 'giraffe' }])
    expect(await holding(await client.call('save'), 'giraffe')).toContain('xl/worksheets/sheet1.xml')
    // and once the room is left, too
    void client.call('xlsx.set', 0, [{ r: 91, c: 1, input: 'okapi' }]).catch(() => {})
    const last = client.call('save')
    collab.close()
    expect((await last).size).toBeGreaterThan(0)
  })

  test('is not held up by a text being composed with an input method', async () => {
    const { copies } = await room(await wordDocx(), ['Ann'])
    const { client, ed } = copies[0]
    let composing = false
    Object.defineProperty(ed.input, 'isComposing', { get: () => composing, configurable: true })
    // (the style is the hub's to order, and is not put in the document while a text is composed)
    void client.call('docx.style', 'h1').catch(() => {})
    composing = true
    await Bun.sleep(60)
    const [c] = await client.call('comments.list')
    void client.call('comments.set', c.id, { ...c, text: 'zebra' })
    const file = await Promise.race([client.call('save'), Bun.sleep(5000)])
    composing = false
    expect(file && (await holding(file, 'zebra'))).toEqual(['word/comments.xml'])
    await settle(copies[0])
  })

  test('has a change that is being made while the session waits for the view', async () => {
    const hub = new CollabHub()
    const { client, collab } = await join('pptx', undefined, hub)
    const bob = await join('pptx', undefined, hub)
    const session = collab.session as unknown as { adapter: Adapter<unknown>; submitAll(ops: unknown[], check: () => Promise<boolean>): Promise<unknown> }
    let go = () => {}
    const view = new Promise<void>((r) => (go = r))
    let waits = false
    // (time and again, as for a text being composed)
    session.adapter.prepare = async (_ops, _later, resting) => {
      waits = true
      await resting(Bun.sleep(30))
      await resting(view)
    }
    const at = { slide: client.info.pptx!.slides[0].path, x: 0.2, y: 0.2 }
    await bob.client.call('comments.set', ID.replace(/1}/, '2}'), { id: ID.replace(/1}/, '2}'), ...note, text: 'okapi', at })
    for (let i = 0; i < 300 && !waits; i++) await Bun.sleep(1)
    void session.submitAll([{ t: 'comment', cid: ID, c: { id: ID, ...note, at } }], async () => (await Bun.sleep(80), true))
    await Bun.sleep(5)
    const file = await Promise.race([client.call('save'), Bun.sleep(5000)])
    go()
    expect(file && (await holding(file, 'zebra'))).toHaveLength(1)
  })

  test('is not held up by a fingerprint of the document', async () => {
    const { client } = await join('xlsx', () => 2, new CollabHub(), 5)
    let asked = false
    later(client, (m) => (m === 'collab.digest' ? ((asked = true), 5000) : 0))
    await client.call('xlsx.set', 0, [{ r: 90, c: 1, input: 'giraffe' }])
    for (let i = 0; i < 300 && !asked; i++) await Bun.sleep(5)
    expect(asked).toBe(true)
    const from = performance.now()
    await client.call('save')
    expect(performance.now() - from).toBeLessThan(4000)
  })

  test('has the changes on their way to the hub, also while they are taken back to be made after those of others', async () => {
    const hub = new CollabHub()
    let slow = 2
    const ann = await join('xlsx', () => slow, hub)
    const bob = await join('xlsx', () => 2, hub)
    later(ann.client)
    let saves = 0
    for (let k = 0; k < 8; k++) {
      slow = 2
      await Bun.sleep(15)
      slow = 60
      void bob.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 200, n: 2 })
      await ann.client.call('xlsx.set', 0, [{ r: 90 + k, c: 1, input: `giraffe${k}.` }])
      slow = 1
      for (const ends = performance.now() + 90; performance.now() < ends; saves++) expect(await holding(await ann.client.call('save'), `giraffe${k}.`)).not.toEqual([])
    }
    expect(saves).toBeGreaterThanOrEqual(8)
  })

  test('has what was answered, also while an accept of all changes is taken back to be made after a page setup of others', async () => {
    const ins = (t: string) => `<w:ins w:id="1" w:author="Bob" w:date="2026-01-01T00:00:00Z"><w:r><w:t>${t}</w:t></w:r></w:ins>`
    const src = await bareDocx(`<w:p>${ins('first')}</w:p>${para('end')}`, {
      files: { 'word/header1.xml': wordPart('hdr', `<w:p>${ins('Head')}</w:p>`) },
      rels: '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>',
    })
    const { copies } = await room(src, ['Ann', 'Bob'])
    const [ann, bob] = copies
    later(ann.client, (m) => (m === 'save' ? 0 : 5))
    await ann.ed.reviewAll(true)
    await settle(...copies)
    let saves = 0
    for (let k = 0; k < 4; k++) {
      ann.wire.ms = 40
      void bob.client.call('docx.page', { ml: 40 + k })
      ann.ed.undo()
      for (let i = 0; i < 300 && ann.ed.busy; i++) await Bun.sleep(1)
      for (const ends = performance.now() + 100; performance.now() < ends; saves++) expect(await holding(await ann.client.call('save'), '<w:ins ')).toContain('word/header1.xml')
      ann.wire.ms = 1
      await settle(...copies)
      ann.ed.redo()
      await settle(...copies)
    }
    expect(saves).toBeGreaterThanOrEqual(4)
  })

  test('has a comment also while it is taken back, once the text being typed on a slide is written', async () => {
    const hub = new CollabHub()
    let slow = 2
    const ann = await join('pptx', () => slow, hub)
    const bob = await join('pptx', () => 2, hub)
    later(ann.client, (m) => (m === 'save' ? 0 : 3))
    // (slides added move the slide being typed on: its text is written first)
    registerHost(ann.client, 'pptx', { flushText: () => Bun.sleep(5), endEditing() {} } as never)
    const slide = ann.client.info.pptx!.slides[0].path
    let saves = 0
    for (let k = 0; k < 5; k++) {
      slow = 40
      void bob.client.call('pptx.slides', { op: 'add', after: -1 }).catch(() => {})
      await ann.client.call('comments.set', ID, { id: ID, ...note, at: { slide, x: 0.2, y: 0.2 } })
      for (const ends = performance.now() + 90; performance.now() < ends; saves++) expect(await holding(await ann.client.call('save'), 'zebra')).toHaveLength(1)
      slow = 2
      await Bun.sleep(60)
    }
    expect(saves).toBeGreaterThanOrEqual(5)
  })

  test('is not held up by a store of unsent changes that does not answer', async () => {
    const never = () => new Promise<never>(() => {})
    const head = { id: 'x', room: 'r', user: 'name:Ann', ops: OPS_REV, kind: 'xlsx', rev: 0, time: 1, batches: [{ id: 'q', n: 1 }], tries: 0, first: 0, count: 1 }
    for (const list of [never, async () => [head]]) {
      const store = { list, read: never, write: never, remove: never, lock: never } as unknown as UnsentStore
      const { client, collab } = await join('xlsx', undefined, undefined, undefined, store, false)
      for (let i = 0; i < 300 && collab.status !== 'syncing'; i++) await Bun.sleep(1)
      await Bun.sleep(20)
      const from = performance.now()
      await client.call('save')
      expect(performance.now() - from).toBeLessThan(2000)
      expect(collab.status).toBe('syncing')
    }
  })

  test('so have the pages of the whole document; what names a place does not wait', async () => {
    const { client, collab } = await join('xlsx')
    void client.call('xlsx.set', 0, [{ r: 2, c: 1, input: 'giraffe' }])
    expect(JSON.stringify(await client.call('pages.svg', { sheets: 'all' }))).toContain('giraffe')
    // (rows that others insert meanwhile would put another cell there)
    const session = collab.session as unknown as { enqueue(fn: () => Promise<void>): void }
    let over = false
    session.enqueue(async () => (await Bun.sleep(1000), void (over = true)))
    await Bun.sleep(1)
    expect((await client.call('xlsx.copy', 0, { r0: 2, c0: 1, r1: 2, c1: 1 })).text).toBe('giraffe')
    await client.call('pages.svg', { sheets: [0] })
    expect(over).toBe(false)
  })

  test('does not wait for the changes asked for after it', async () => {
    const { client, collab } = await join('xlsx')
    const done: string[] = []
    const set = (r: number, what: string) => void client.call('xlsx.set', 0, [{ r, c: 1, input: what }]).then(() => done.push(what))
    set(90, 'before')
    const read = collab.session.whole(async () => void done.push('read'))
    set(91, 'after')
    set(92, 'after that')
    await read
    await collab.session.idle()
    expect(done).toEqual(['before', 'read', 'after', 'after that'])
  })

  test('waits for the task at work and the changes before it, not for all that is queued', async () => {
    const { client, collab } = await join('xlsx')
    const session = collab.session as unknown as { enqueue(fn: () => Promise<void>): void; whole<T>(read: () => Promise<T>): Promise<T> }
    const done: string[] = []
    const task = (name: string) => session.enqueue(async () => (await Bun.sleep(5), void done.push(name)))
    const read = (name: string) => session.whole(async () => void done.push(name))
    await read('at once')
    task('first')
    task('second')
    await Promise.resolve()
    await read('read')
    await collab.session.idle()
    // (a change asked for before it, behind all that)
    task('behind')
    task('behind too')
    await Promise.resolve()
    void client.call('xlsx.set', 0, [{ r: 90, c: 1, input: 'giraffe' }]).then(() => done.push('change'))
    await read('read it')
    // (one that fails is told to its caller, and the session goes on)
    task('third')
    await Promise.resolve()
    expect(await session.whole(() => { throw new Error('no') }).catch((e: Error) => e.message)).toBe('no')
    task('fourth')
    await collab.session.idle()
    expect(done).toEqual(['at once', 'first', 'read', 'second', 'behind', 'behind too', 'change', 'read it', 'third', 'fourth'])
  })
})
