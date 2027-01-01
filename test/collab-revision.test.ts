/**
 * The revision of the operations a client speaks (`OPS_REV`): a room's copies all speak one, the highest that joined.
 * A client of a lower one is refused, and those connected when a newer one joins are told to load the editor again.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { CollabHub, type HubConnection } from '../src/collab/hub'
import { CSV_REV, DIAGRAM_REV, DRAWN_REV, HTML_REV, MARKDOWN_HTML_REV, MARKDOWN_ITEM_REV, MARKDOWN_REV, MARKDOWN_RULE_REV, MISNESTED_REV, needsRev, OPS_REV, type Batch, type ClientMsg, type HubMsg, type Snapshot } from '../src/collab/protocol'
import { MemoryBlobStore, RoomStore } from '../src/collab/store'
import { MemoryTransport } from '../src/collab/transport'
import { docxHost } from '../src/collab/docx-host'
import { DocumentClient } from '../src/core/worker/client'
import { baseOf, prepareOf } from './collab-fuzz-lib'
import { opInsert } from '../src/react/edit/input'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const NEWER = 'This shared document needs a newer version of the editor'
const MOVED = 'This shared document is now edited with a newer version of the editor: load the page again to go on'

/** a client as the hub sees one: what it was sent, and its connection */
async function client(hub: CollabHub, hello: Partial<Extract<ClientMsg, { t: 'hello' }>> & { name: string }): Promise<{ got: HubMsg[]; conn: HubConnection }> {
  const got: HubMsg[] = []
  const conn = hub.connect((m) => got.push(m))
  const { name, ...rest } = hello
  conn.receive({ t: 'hello', room: 'r', user: { name }, ...rest })
  for (let i = 0; i < 100 && !got.length; i++) await sleep(2)
  return { got, conn }
}
const kinds = (got: HubMsg[]) => got.map((m) => (m.t === 'error' ? m.message : m.t))

describe('the revision of a room', () => {
  test('clients that say none work together as before', async () => {
    const hub = new CollabHub()
    const a = await client(hub, { name: 'a' })
    const b = await client(hub, { name: 'b' })
    a.conn.receive({ t: 'ops', id: 'x1', base: 0, ops: [{ n: 1 }] })
    await sleep(5)
    expect(kinds(a.got)).toEqual(['welcome', 'join', 'batch'])
    expect(kinds(b.got)).toEqual(['welcome', 'batch'])
    expect(hub.rooms.get('r')!.rev).toBe(0)
    expect(hub.rooms.get('r')!.log[0].rev).toBeUndefined()
  })

  test('a newer client joins: the room is its revision, and the copies of an older one are told to load the editor again', async () => {
    const hub = new CollabHub()
    const old = await client(hub, { name: 'old' })
    const same = await client(hub, { name: 'same', rev: 1 })
    expect(kinds(old.got)).toEqual(['welcome', 'join', MOVED])
    const r = hub.rooms.get('r')!
    expect([r.rev, [...r.peers.values()].map((p) => p.info.name)]).toEqual([1, ['same']])
    // what the old one sends now is not of the room, and it cannot join again as it is
    old.conn.receive({ t: 'ops', id: 'x1', base: 0, ops: [{ n: 1 }] })
    old.conn.receive({ t: 'hello', room: 'r', user: { name: 'old' } })
    await sleep(5)
    expect(kinds(old.got).slice(3)).toEqual(['Not joined', NEWER])
    expect(r.seq).toBe(0)
    // (the newer one saw it leave, and is alone in a room of its revision)
    expect(kinds(same.got)).toEqual(['welcome', 'leave'])
    const peer = await client(hub, { name: 'peer', rev: 1 })
    same.conn.receive({ t: 'ops', id: 'y1', base: 0, ops: [{ n: 1 }] })
    await sleep(5)
    expect(kinds(peer.got)).toEqual(['welcome', 'batch'])
    expect(r.log[0].rev).toBe(1)
    // closing the connection that was taken out changes nothing
    old.conn.close()
    expect(r.peers.size).toBe(2)
  })

  test('a room keeps the revision of what it holds: after a restart, from its log or from its snapshot', async () => {
    const batch = (seq: number, rev?: number): Batch => ({ seq, site: 1, base: seq - 1, id: `b${seq}`, ops: [{ n: seq }], ...(rev ? { rev } : {}) })
    const fromLog = new CollabHub({ loadLog: () => [batch(1), batch(2, 1)] })
    expect(kinds((await client(fromLog, { name: 'old' })).got)).toEqual([NEWER])
    expect(fromLog.rooms.get('r')!.peers.size).toBe(0)
    expect(kinds((await client(fromLog, { name: 'new', rev: 1 })).got)).toEqual(['welcome'])
    // (the batches of revision 1 are in the snapshot, and no longer in the log)
    const snapshot: Snapshot = { seq: 2, ctx: [], rev: 1 }
    const fromSnap = new CollabHub({ loadLog: () => ({ log: [batch(3)], snapshot }) })
    expect(kinds((await client(fromSnap, { name: 'old', base: 2 })).got)).toEqual([NEWER])
    expect(kinds((await client(fromSnap, { name: 'new', base: 2, rev: 1 })).got)).toEqual(['welcome'])
    // a reconnecting client is held to it too
    expect(kinds((await client(fromSnap, { name: 'back', have: 3 })).got)).toEqual([NEWER])
  })

  test('the fingerprints of the copies that were taken out are not held against the newer one', async () => {
    const hub = new CollabHub()
    const a = await client(hub, { name: 'a' })
    const b = await client(hub, { name: 'b' })
    for (const x of [a, b]) x.conn.receive({ t: 'digest', seq: 0, d: 'of-the-old-revision' })
    const c = await client(hub, { name: 'c', rev: 1 })
    // (the same document, as its revision fingerprints it)
    c.conn.receive({ t: 'digest', seq: 0, d: 'of-the-new-revision' })
    await sleep(5)
    expect(kinds(c.got)).toEqual(['welcome', 'leave', 'leave'])
  })

  test('a revision the hub does not know is refused, and takes nobody out', async () => {
    const hub = new CollabHub()
    const a = await client(hub, { name: 'a', rev: OPS_REV })
    const far = await client(hub, { name: 'far', rev: OPS_REV + 1 })
    expect(kinds(far.got)).toEqual(['The server of this shared document runs an older version than this editor'])
    expect(kinds(a.got)).toEqual(['welcome'])
    expect([hub.rooms.get('r')!.rev, hub.rooms.get('r')!.peers.size]).toEqual([OPS_REV, 1])
    // (a hub that only relays, told to: the room moves)
    const relay = new CollabHub({ maxRev: OPS_REV + 1 })
    const old = await client(relay, { name: 'old', rev: OPS_REV })
    expect(kinds((await client(relay, { name: 'far', rev: OPS_REV + 1 })).got)).toEqual(['welcome', 'leave'])
    expect(kinds(old.got).at(-1)).toBe(MOVED)
  })

  test('a malformed revision is no hello', async () => {
    const hub = new CollabHub()
    const got: HubMsg[] = []
    hub.connect((m) => got.push(m)).receive({ t: 'hello', room: 'r', user: { name: 'x' }, rev: -1 } as never)
    expect(kinds(got)).toEqual(['Malformed message'])
  })

  test('this editor says its revision; `compact` and the store keep it with the snapshot', async () => {
    const hub = new CollabHub()
    const file = await baseOf('xlsx')
    const c = await DocumentClient.open(file, { worker: false })
    await prepareOf('xlsx', c)
    const collab = startCollab(c, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: 'Ann' } })
    for (let i = 0; i < 300 && collab.status !== 'live'; i++) await sleep(5)
    await c.call('xlsx.set', 0, [{ r: 1, c: 0, input: 'cherry' }])
    for (let i = 0; i < 300 && (collab.pending || !hub.rooms.get('r')?.log.length); i++) await sleep(5)
    const r = hub.rooms.get('r')!
    expect([r.rev, r.log[0].rev]).toEqual([OPS_REV, OPS_REV])
    const server = await DocumentClient.open(file, { worker: false })
    await prepareOf('xlsx', server)
    const snap = await compact(server, { batches: r.log })
    expect(snap.rev).toBe(OPS_REV)
    // (and one taken from it, with nothing after: the revision of what it holds)
    const next = await DocumentClient.open(await server.call('save'), { worker: false })
    await prepareOf('xlsx', next)
    expect((await compact(next, { from: snap, batches: [] })).rev).toBe(OPS_REV)
    // a history made by a newer editor than this one is not applied (a server older than its clients takes no snapshot)
    const newer = await DocumentClient.open(file, { worker: false })
    await prepareOf('xlsx', newer)
    await expect(compact(newer, { batches: r.log.map((b) => ({ ...b, rev: OPS_REV + 1 })) })).rejects.toThrow('newer version of the editor')
    newer.destroy()
    const store = new RoomStore(new MemoryBlobStore(), { flushMs: 0 })
    const head = await store.create('r', new Uint8Array([1]), { name: 'a.xlsx', type: 'application/octet-stream' })
    for (const b of r.log) store.append('r', b)
    await store.flush()
    await store.save('r', head, { ...snap, sites: r.nextSite }, new Uint8Array(await (await server.call('save')).arrayBuffer()))
    expect((await store.snapshot('r', snap.seq))!.rev).toBe(OPS_REV)
    expect((await store.batches('r', 0))[0].rev).toBe(OPS_REV)
    // a hub that loads the room from the store refuses a client from before
    const again = new CollabHub({ loadLog: (room) => store.load(room) })
    expect(kinds((await client(again, { name: 'old', base: snap.seq })).got)).toEqual([NEWER])
    for (const x of [c, server, next]) x.destroy()
    collab.close()
  })
})

const EARLIER = 'This shared document holds changes made with an older version of the editor, which cannot be applied to this file as it is read now: save it with the older version and share the saved file'

describe('a Markdown room stored before the file was read as CommonMark', () => {
  const MD = new TextEncoder().encode('- a\n  - b\n\nText\n')
  /** what the old editor left: a batch of revision 1 (that of v0.23.1) */
  const old = [{ t: 'del', pid: 2 }]
  const stored = async () => {
    const hub = new CollabHub()
    const a = await client(hub, { name: 'before', rev: 1 })
    a.conn.receive({ t: 'ops', id: 'x1', base: 0, ops: old })
    await sleep(5)
    return { hub, a }
  }

  test('a copy of the Markdown file is refused, the room stays as it was, and those of before go on', async () => {
    const { hub, a } = await stored()
    const doc = await DocumentClient.open(new File([MD], 'a.md'), { worker: false })
    await docxHost(doc)
    const collab = startCollab(doc, { transport: new MemoryTransport(hub), room: 'r', user: { name: 'new' } })
    for (let i = 0; i < 200 && collab.status !== 'error'; i++) await sleep(5)
    expect([collab.status, collab.session.error]).toEqual(['error', EARLIER])
    const r = hub.rooms.get('r')!
    expect([r.rev, r.seq, r.peers.size]).toEqual([1, 1, 1])
    expect(kinds(a.got)).toEqual(['welcome', 'batch'])
    collab.close()
    doc.destroy()
  })

  test('a document that is no Markdown file joins it: its paragraphs are read as before', async () => {
    const { hub } = await stored()
    const b = await client(hub, { name: 'new', rev: OPS_REV })
    // (joined, and those of before are told to load the editor again, as after any new revision)
    expect(kinds(b.got)).toEqual(['welcome', 'leave'])
  })

  test('a snapshot of before is refused too, and `compact` does not apply the history of before', async () => {
    const { hub } = await stored()
    const doc = await DocumentClient.open(new File([MD], 'a.md'), { worker: false })
    await expect(compact(doc, { batches: hub.rooms.get('r')!.log })).rejects.toThrow('made with an older version of the editor')
    await expect(compact(doc, { from: { seq: 1, ctx: [], rev: 1, init: [] }, batches: [] })).rejects.toThrow('made with an older version of the editor')
    hub.rooms.get('r')!.log.length = 0
    expect(hub.snapshot('r', { seq: 1, ctx: [], rev: 1 })).toBe(true)
    const b = await client(hub, { name: 'new', rev: OPS_REV, needs: MARKDOWN_REV, base: 1, init: true })
    expect(kinds(b.got)).toEqual([EARLIER])
    doc.destroy()
  })

  test('a room just stored, with no history, is joined, and `compact` makes and checks a snapshot of a new one', async () => {
    const store = new RoomStore(new MemoryBlobStore(), { flushMs: 0 })
    await store.create('r', MD, { name: 'a.md', type: '' })
    const hub = new CollabHub({ onBatch: (room, b) => store.append(room, b), loadLog: (room) => store.load(room) })
    const open = () => DocumentClient.open(new File([MD], 'a.md'), { worker: false })
    const doc = await open()
    const host = await docxHost(doc)
    const collab = startCollab(doc, { transport: new MemoryTransport(hub), room: 'r', user: { name: 'new' } })
    for (let i = 0; i < 200 && collab.status !== 'error' && collab.status !== 'live'; i++) await sleep(5)
    expect([collab.status, collab.session.error]).toEqual(['live', undefined])
    opInsert(host.editor, { a: { pa: '2', o: 0 }, f: { pa: '2', o: 0 } }, 'new ')
    for (let i = 0; i < 200 && (collab.pending || !hub.rooms.get('r')!.log.length); i++) await sleep(5)
    const server = await open()
    const snap = await compact(server, { batches: hub.rooms.get('r')!.log, fresh: open })
    expect([snap.seq, snap.rev]).toEqual([1, OPS_REV])
    collab.close()
    doc.destroy()
    server.destroy()
  })
})

test('a Markdown file with HTML in it, and no other, says that it is read anew', async () => {
  for (const [md, anew] of [['a<br>b\n', true], ['<!-- c -->\n', true], ['<div>\nx\n</div>\n', true], ['a <b>b</b>\n', true], ['see <http://a.test> and a < b\n', undefined]] as const) {
    const doc = await DocumentClient.open(new File([md], 'a.md'), { worker: false })
    expect([md, doc.info?.readHtml]).toEqual([md, anew])
    doc.destroy()
  }
})

describe('the documents a diagram is drawn into', () => {
  test('a client of a Markdown or diagram file needs the revision that draws them as now', () => {
    for (const imported of ['mermaid', 'plantuml']) expect([imported, needsRev({ imported, kind: 'docx' })]).toEqual([imported, DRAWN_REV])
    for (const imported of ['markdown', 'html']) expect([imported, needsRev({ imported, kind: 'docx', readHtml: true, umlBlocks: true })]).toEqual([imported, DRAWN_REV])
    expect(needsRev({ imported: 'graphviz', kind: 'docx' })).toBe(DIAGRAM_REV)
    expect(needsRev({ imported: 'html', kind: 'docx' })).toBe(HTML_REV)
    expect(needsRev({ imported: 'markdown', kind: 'docx' })).toBe(MARKDOWN_REV)
    expect(needsRev({ imported: 'markdown', kind: 'docx', readHtml: true })).toBe(MARKDOWN_HTML_REV)
    expect([DIAGRAM_REV, MARKDOWN_REV, OPS_REV].every((r) => r >= 77)).toBe(true)
  })

  const FILES: [name: string, text: string, needs: number][] = [
    ['a.puml', '@startuml\ncreate Ann\n@enduml\n', DRAWN_REV],
    ['a.mmd', 'sequenceDiagram\ndestroy Ann\n', DRAWN_REV],
    ['a.dot', 'digraph { a -> b }\n', DIAGRAM_REV],
    ['a.md', 'a\n\n```mermaid\nsequenceDiagram\ndestroy Ann\n```\n\nb\n', DRAWN_REV],
    ['a.md', '- a\n\n  ~~~~ PUML title\n  create Ann\n  ~~~~\n', DRAWN_REV],
    ['a.md', 'a\n\n```mmd\nsequenceDiagram\ndestroy Ann\n```\n', DRAWN_REV],
    ['a.md', 'a\n\n~~~uml\ncreate Ann\n~~~\n', DRAWN_REV],
    ['a.md', 'a\n\n<div class="mermaid">\nsequenceDiagram\ndestroy Ann\n</div>\n', DRAWN_REV],
    ['a.md', 'a plantuml text\n\n```dot\ndigraph { mermaid }\n```\n', MARKDOWN_REV],
    ['a.md', 'a <b>b</b>\n', MARKDOWN_HTML_REV],
    ['a.md', '- a\n- ## b\n', MARKDOWN_ITEM_REV],
    ['a.md', '> 1. a\n>    ===\n', MARKDOWN_ITEM_REV],
    ['a.md', '- a\n\n  ## b\n\n## c\n', MARKDOWN_REV],
    ['a.md', '---\n\n# a\n\n---\n\nb\n', MARKDOWN_RULE_REV],
    ['a.md', '\uFEFF---\r\na\r\n...\r\n\r\nb\r\n', MARKDOWN_RULE_REV],
    ['a.md', '---\ntitle: a\n---\n\nb\n', MARKDOWN_REV],
    ['a.md', '---\n\na\n\nb\n', MARKDOWN_REV],
    ['a.html', '<p>a</p><pre class="mermaid">sequenceDiagram\ndestroy Ann</pre><p>b</p>', DRAWN_REV],
    ['a.html', "<p>a</p><pre><code class='x language-plantuml'>@startuml\ncreate Ann\n@enduml</code></pre><p>b</p>", DRAWN_REV],
    ['a.html', '<p>a</p><pre><code class=lang-uml>create Ann</code></pre>', DRAWN_REV],
    ['a.html', '<p>a mermaid</p><pre class="graphviz">digraph { a -> b }</pre>', HTML_REV],
    ['a.html', '<table><td>a</td></table>', MISNESTED_REV],
    ['a.html', '<div><table><tr><td>a</div>b</td></tr></table></div>', MISNESTED_REV],
    ['a.html', '<p>a</br>b</p>', MISNESTED_REV],
    ['a.html', '<table><thead><tr><th>a<tbody><tr><td>b<tfoot><tr><td>c</table>', HTML_REV],
    ['a.html', '<table><thead><tr><th>a<tfoot><tr><td>c<tbody><tr><td>b</table>', MISNESTED_REV],
    ['a.html', '<p>&copy; 2024, a&nbsp;b AT&T</p>', HTML_REV],
    ['a.html', '<p>&copy2024</p>', MISNESTED_REV],
    ['a.html', '<p>&#150;</p>', MISNESTED_REV],
    ['a.html', '<h1>a</h2>b', MISNESTED_REV],
    ['a.html', '<style>q{quotes:none}</style><p>a <q>b</q></p>', HTML_REV],
    ['a.html', '<p>a <q>b</q></p>', MISNESTED_REV],
    ['a.html', '<table><tr><td>a<table><tr><td>b</td><td>c</td></tr></table></td></tr></table>', HTML_REV],
    ['a.html', '<table><tr><td>a<table><tr><td></td><td>c</td></tr></table></td></tr></table>', MISNESTED_REV],
    ['a.html', '<table><tr><td>a<table><tr><td>b</td>\n<td>c</td></tr></table></td></tr></table>', MISNESTED_REV],
    ['a.html', '<table><tr><td>a<table><tr><td>b</td><td><p>c</p></td></tr></table></td></tr></table>', MISNESTED_REV],
    ['a.md', 'a\n\n<table>\n<td>a</td>\n</table>\n', MISNESTED_REV],
    ['a.md', 'a\n\n<p>a <q>b</q></p>\n', MISNESTED_REV],
  ]
  for (const [name, text, needs] of FILES)
    test(`a room of ${JSON.stringify(text.slice(0, 40))} (${name}) edited before revision ${needs} is refused, one edited at it is joined`, async () => {
      for (const rev of [needs - 1, needs]) {
        const hub = new CollabHub()
        const a = await client(hub, { name: 'before', rev })
        a.conn.receive({ t: 'ops', id: 'x1', base: 0, ops: [{ t: 'text', pid: 1, at: 0, del: 0, ins: [] }] })
        await sleep(5)
        const doc = await DocumentClient.open(new File([text], name), { worker: false })
        await docxHost(doc)
        const collab = startCollab(doc, { transport: new MemoryTransport(hub), room: 'r', user: { name: 'new' } })
        for (let i = 0; i < 200 && collab.status !== 'error' && collab.status !== 'live'; i++) await sleep(5)
        expect([rev, collab.status, collab.session.error]).toEqual([rev, ...(rev < needs ? ['error', EARLIER] : ['live', undefined])])
        expect(hub.rooms.get('r')!.seq).toBe(1)
        collab.close()
        doc.destroy()
      }
    })
})

describe('a CSV file that opens as another table than before', () => {
  const OTHERWISE: [string, string | Uint8Array, string][] = [
    ['a title above `;`', 'Stock\nItem;Price\nPen;5\n', 'a.csv'],
    ['a quoted header of two lines', '"a\n(b)";c;d\n1;2;3,5\n', 'a.csv'],
    ['`|`', 'name|qty\npen|3\n', 'a.csv'],
    ['a `sep=` line', 'sep=,\na,b\n', 'a.csv'],
    ['a `sep=` line of a tab file', 'sep=\t\na\tb\n', 'a.tsv'],
    ['a `sep=` line in UTF-16', new Uint8Array(Buffer.from('\uFEFFsep=;\r\na;b\r\n', 'utf16le')), 'a.csv'],
  ]
  const AS_BEFORE: [string, string | Uint8Array, string][] = [
    ['commas', 'a,b\n1,2\n', 'a.csv'],
    ['semicolons', 'a;b\n1,5;2\n', 'a.csv'],
    ['one column of lists', 'tags\nred;green\n', 'a.csv'],
    ['tabs', 'a\tb\n1\t2\n', 'a.tsv'],
    ['Windows-1252', new Uint8Array([0x80, 0x3b, 0x62, 0x0a, 0x31, 0x3b, 0xe9, 0x0a]), 'a.csv'],
    ['an empty file', '', 'a.csv'],
  ]
  const open = (file: string | Uint8Array, name: string) => DocumentClient.open(new File([file as BlobPart], name), { worker: false })

  test('only its room asks for the new revision', async () => {
    for (const [what, file, name] of [...OTHERWISE, ...AS_BEFORE]) {
      const doc = await open(file, name)
      expect([what, needsRev(doc.info)]).toEqual([what, OTHERWISE.some((o) => o[0] === what) ? CSV_REV : 0])
      doc.destroy()
    }
  })

  test('a history of before is not applied to it, and is to a file read as before', async () => {
    for (const [file, refused] of [['name|qty\npen|3\n', true], ['name,qty\npen,3\n', false]] as const) {
      const hub = new CollabHub()
      const old = hub.connect(() => {})
      old.receive({ t: 'hello', room: 'r', user: { name: 'before' }, rev: CSV_REV - 1 })
      await sleep(5)
      old.receive({ t: 'ops', id: 'x1', base: 0, ops: [{ t: 'set', id: 'o1', sheet: 'xl/worksheets/sheet1.xml', cells: [{ r: 0, c: 0, input: 'x', read: ['s'] }] }] })
      await sleep(5)
      const doc = await open(file, 'a.csv')
      if (refused) await expect(compact(doc, { batches: hub.rooms.get('r')!.log })).rejects.toThrow('history of this delimited file')
      await doc.call('xlsx.load', 0)
      const collab = startCollab(doc, { transport: new MemoryTransport(hub), room: 'r', user: { name: 'now' } })
      for (let i = 0; i < 200 && collab.status !== 'error' && collab.status !== 'live'; i++) await sleep(5)
      expect(collab.status).toBe(refused ? 'error' : 'live')
      if (refused) expect(String(collab.session.error)).toContain('cannot be applied to this file as it is read now')
      expect([hub.rooms.get('r')!.seq]).toEqual([1])
      collab.close()
      doc.destroy()
    }
  })
})
