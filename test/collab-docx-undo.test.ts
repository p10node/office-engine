/** undo and redo in a shared document after someone else changed the same text (#477, #432): see src/collab/docx-trace.ts */
import { afterEach, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, para, table } from './docx-builder'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'

const open: { collab: { close(): void }; client: DocumentClient }[] = []
afterEach(() => open.splice(0).forEach((x) => (x.collab.close(), x.client.destroy())))
const at = (a: number, o: number, b = a, p = o) => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
const text = (blocks: any[]) => blocks.map((b) => (b.t === 'p' ? b.runs.map((r: any) => r.text ?? '').join('') : '[t]')).join(' | ')

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...(b as any[])))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type Copy = Awaited<ReturnType<typeof load>> & { wire: MemoryTransport; collab: ReturnType<typeof startCollab> }
async function two(body: string) {
  const hub = new CollabHub()
  const src = await bareDocx(body)
  /** ms a message of each takes */
  const lag = [0, 0]
  const cs: Copy[] = []
  /** one more copy of the document (`base`: from the snapshot there) */
  const join = async (base = 0) => {
    const [x, i] = [await load(src), cs.length]
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
    const wire = new MemoryTransport(hub, () => lag[i] ?? 0)
    const c = { ...x, wire, collab: startCollab(x.client, { transport: wire, room: 'd', user: { name: 'ABC'[i] }, base }) }
    open.push(c)
    cs.push(c)
    return c
  }
  await join()
  await join()
  /** the document once everyone has everything: the same for both, and in the file */
  const shows = async () => {
    for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
      await new Promise<void>((r) => (lag.some((ms) => ms) ? setTimeout(r, 1) : setImmediate(r)))
      if (cs.every((c) => !c.collab.pending && c.collab.status === 'live' && !(c.ed as any).busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1 && i > 20) break
    }
    const now = text(cs[0].st.blocks)
    for (const c of cs) expect(text(c.st.blocks)).toBe(now)
    for (const c of cs) {
      const saved = await load((await c.client.call('save')) as Blob)
      expect(text(saved.st.blocks)).toBe(now)
      saved.client.destroy()
    }
    return now
  }
  await shows()
  /** a snapshot of the room as it is now */
  const snapshot = async () => {
    const client = await DocumentClient.open(src, { worker: false })
    const snap = await compact(client, { batches: hub.rooms.get('d')!.log })
    client.destroy()
    expect(hub.snapshot('d', snap)).toBe(true)
    return snap.seq
  }
  return { a: cs[0].ed, b: cs[1].ed, cs, hub, lag, join, snapshot, shows }
}
const ABOUT = para('Alpha') + table([['t']]) + para('Beta')

for (const first of ['undo', 'typing']) {
  for (const [typed, backspaces, correction, redo, expected] of [
    ['helo', 1, '', false, 'abcdhelefgh'],
    ['123', 2, '', false, 'abcd1efgh'],
    ['teh', 2, 'he', false, 'abcdtheefgh'],
    ['123', 0, '', true, 'aXY1efgh'],
  ] as const) {
    test(`typing ${typed} and correcting it across a replacement undo${redo ? ' and redo' : ''}: ${first} first`, async () => {
      const { a, b, lag, shows } = await two(para('abcdefgh'))
      opInsert(b, at(0, 1, 0, 4), 'XY')
      expect(await shows()).toBe('aXYefgh')
      lag[first === 'undo' ? 0 : 1] = 10
      opInsert(a, at(0, 2), typed)
      for (let i = 0; i < backspaces; i++) opBackspace(a, at(0, 2 + typed.length - i))
      if (correction) opInsert(a, at(0, 3), correction)
      if (redo) opDelete(a, at(0, 3, 0, 5))
      b.undo()
      if (redo) b.redo()
      expect(await shows()).toBe(expected)
    })
  }
}

test('#477: typed in the text a deletion over a table left, redone and undone', async () => {
  const { a, b, shows } = await two(ABOUT)
  opDelete(a, at(0, 1, 2, 1))
  expect(await shows()).toBe('Aeta')
  a.undo()
  expect(await shows()).toBe('Alpha | [t] | Beta')
  opInsert(b, at(2, 2), 'XY')
  await shows()
  a.redo()
  expect(await shows()).toBe('AeXYta')
  a.undo()
  expect(await shows()).toBe('Alpha | [t] | BeXYta')
})

test('#477: Enter in the text a deletion over a table left', async () => {
  const { a, b, shows } = await two(ABOUT)
  opDelete(a, at(0, 1, 2, 1))
  await shows()
  opEnter(b, at(0, 2))
  expect(await shows()).toBe('Ae | ta')
  a.undo()
  expect(await shows()).toBe('Alpha | [t] | Be | ta')
  a.redo()
  expect(await shows()).toBe('Ae | ta')
})

test('#477: both delete the same text at the same moment; undone at the same moment, or in turn', async () => {
  for (const once of [true, false]) {
    const { a, b, shows } = await two(para('abcd'))
    opDelete(a, at(0, 0, 0, 3))
    opDelete(b, at(0, 0, 0, 3))
    expect(await shows()).toBe('d')
    a.undo()
    if (!once) expect(await shows()).toBe('d')
    b.undo()
    expect(await shows()).toBe('abcd')
    a.redo()
    expect(await shows()).toBe('d')
  }
})

test('#477: a table inserted while the paragraphs around it were joined, before a page break', async () => {
  const { a, b, shows } = await two(para('abc') + '<w:p><w:r><w:t>def</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>ghi</w:t></w:r></w:p>')
  a.input.sel = () => at(0, 3)
  a.insertTable(1, 1)
  opDelete(b, at(0, 1, 1, 1))
  const first = await shows()
  a.undo()
  expect((await shows()).replace(/[ |]/g, '')).toBe('aefghi')
  a.redo()
  expect((await shows()).replaceAll(' ', '')).toBe(first.replaceAll(' ', ''))
})

test('#477: a deletion undone before it reached the room, where another took out some of the same, stays undone', async () => {
  const { a, b, lag, shows } = await two(ABOUT)
  lag[0] = 10
  opDelete(a, at(0, 1, 2, 1))
  // (sent on its own, the undo after it)
  await new Promise((r) => setTimeout(r, 3))
  a.undo()
  b.replaceBlocks(1, 1, [], null)
  expect(await shows()).toBe('Alpha | Beta')
  b.undo()
  expect(await shows()).toBe('Alpha | [t] | Beta')
})

test('#477: typed over text of which others took some out at the same moment: it stays where it was typed', async () => {
  const { a, b, lag, shows } = await two(para('abcd'))
  lag[0] = 10
  opInsert(a, at(0, 2, 0, 4), 'X')
  opInsert(b, at(0, 3), 'Y')
  opDelete(b, at(0, 0, 0, 3))
  expect(await shows()).toBe('XY')
  b.undo()
  expect(await shows()).toBe('abXY')
  a.undo()
  expect(await shows()).toBe('abcYd')
})

test('#477: a table that another put back already, beside another paragraph by now, does not come back a second time', async () => {
  const { a, b, lag, shows } = await two(ABOUT)
  lag[0] = 10
  opDelete(a, at(0, 1, 2, 1))
  a.undo()
  opEnter(b, at(0, 1))
  b.replaceBlocks(2, 1, [], null)
  expect(await shows()).toBe('A | lpha | Beta')
  b.undo()
  b.undo()
  expect((await shows()).split('[t]').length).toBe(2)
  b.redo()
  expect((await shows()).split('[t]').length).toBe(2)
})

test('#432: another types inside what one typed', async () => {
  const { a, b, shows } = await two(para('one'))
  opInsert(a, at(0, 3), ' typed')
  await shows()
  opInsert(b, at(0, 6), 'BOB')
  expect(await shows()).toBe('one tyBOBped')
  a.undo()
  expect(await shows()).toBe('oneBOB')
  a.redo()
  expect(await shows()).toBe('one tyBOBped')
  b.undo()
  expect(await shows()).toBe('one typed')
})

test('another made the text bold: what comes back is as it was, the rest stays bold', async () => {
  const { a, b, shows } = await two(para('a\u{1f600}b'))
  const looks = () => (a as any).st.blocks[0].runs.map((r: any) => [r.text, !!r.s?.b])
  opInsert(a, at(0, 1, 0, 3), '\u{1f602}')
  await shows()
  b.input.sel = () => at(0, 0, 0, 4)
  b.format({ b: true }, { b: true })
  await shows()
  a.undo()
  expect(await shows()).toBe('a\u{1f600}b')
  expect(looks()).toEqual([['a', true], ['\u{1f600}', false], ['b', true]])
  a.redo()
  expect(await shows()).toBe('a\u{1f602}b')
  expect(looks()).toEqual([['a\u{1f602}b', true]])
})

test('one person alone: no step is worked out from the log', async () => {
  const { a, shows } = await two(para('abc'))
  a.onTurn = () => { throw new Error('asked') }
  opInsert(a, at(0, 1), 'X')
  opEnter(a, at(0, 2))
  a.undo()
  a.undo()
  expect(await shows()).toBe('abc')
  a.redo()
  a.redo()
  expect(await shows()).toBe('aX | bc')
})

test('one who joins between two undos of others sees the same, and undoes and redoes its own steps', async () => {
  const { a, b, lag, join, shows } = await two(ABOUT)
  opDelete(a, at(0, 1, 2, 1))
  await shows()
  opInsert(b, at(0, 2), 'XY')
  await shows()
  lag[0] = lag[1] = 5
  a.undo()
  b.undo()
  const c = await join()
  expect(await shows()).toBe('Alpha | [t] | Beta')
  opDelete(c.ed, at(0, 3, 2, 2))
  await shows()
  b.redo()
  // (what 'XY' was typed in is still there, but for the start of its paragraph)
  expect(await shows()).toBe('AlpXYta')
  c.ed.undo()
  expect(await shows()).toBe('Alpha | [t] | BeXYta')
  a.redo()
  expect(await shows()).toBe('AeXYta')
  c.ed.redo()
  a.undo()
  expect(await shows()).toBe('AlpXYta')
})

test('one who joined from a snapshot: steps from before it are known by their operations only', async () => {
  const { a, b, join, snapshot, shows } = await two(para('abcdef'))
  opEnter(b, at(0, 3))
  await shows()
  const c = await join(await snapshot())
  expect(await shows()).toBe('abc | def')
  // its own step beside what others do since: as for everyone
  opDelete(c.ed, at(1, 0, 1, 2))
  await shows()
  opInsert(a, at(1, 1), 'X')
  await shows()
  c.ed.undo()
  expect(await shows()).toBe('abc | defX')
  // it took out what a step from before put in, which is undone since: nobody told this copy that it was that step's
  let said = 0
  c.ed.onLeftOut = () => said++
  opDelete(c.ed, at(0, 2, 1, 1))
  expect(await shows()).toBe('abefX')
  b.undo()
  await shows()
  c.ed.undo()
  expect([await shows(), said]).toEqual(['abefX', 1])
})

test('a connection lost in the middle of an undo: before it reached the room, and before the answer came', async () => {
  for (const reached of [false, true]) {
    const { a, b, cs, hub, lag, shows } = await two(ABOUT)
    opDelete(a, at(0, 1, 2, 1))
    await shows()
    opInsert(b, at(0, 2), 'XY')
    await shows()
    lag[0] = 5
    a.undo()
    const { rev } = cs[1].collab.session
    while (reached && hub.rooms.get('d')!.published === rev) await new Promise((r) => setTimeout(r, 1))
    cs[0].wire.drop()
    opInsert(b, at(reached ? 2 : 0, 0), 'Z')
    b.undo()
    b.undo()
    b.redo()
    cs[0].wire.connect()
    expect(await shows()).toBe('Alpha | [t] | BeXYta')
    a.redo()
    expect(await shows()).toBe('AeXYta')
    a.undo()
    b.undo()
    expect(await shows()).toBe('Alpha | [t] | Beta')
  }
})

test('back with another number, as the server was started again: its operations are still one author\'s', async () => {
  const { a, b, cs, hub, lag, shows } = await two(para('abcdef'))
  cs[0].wire.drop()
  opInsert(a, at(0, 0), 'XY')
  hub.rooms.get('d')!.keys.clear()
  lag[0] = 5
  cs[0].wire.connect()
  while (cs[0].collab.status !== 'live') await new Promise((r) => setTimeout(r, 1))
  expect(cs[0].collab.session.site).toBe(3)
  // (made with 'XY' in the document, which the room does not have yet)
  opDelete(a, at(0, 4, 0, 6))
  expect(await shows()).toBe('XYabef')
  opInsert(b, at(0, 6), 'Z')
  await shows()
  a.undo()
  expect(await shows()).toBe('XYabcdefZ')
  opInsert(b, at(0, 9), '!')
  await shows()
  a.redo()
  expect(await shows()).toBe('XYabefZ!')
  a.undo()
  a.undo()
  expect(await shows()).toBe('abcdefZ!')
})

test('in a room with an older editor, whose operations say nothing of this: both hold the same document, undo takes back the own step', async () => {
  const { a, b, cs, shows } = await two(ABOUT)
  const session = cs[1].collab.session as any
  const push = session.push.bind(session)
  session.push = ({ id: _i, saw: _s, turn: _t, ...op }: any, undo: unknown) => push(op, undo)
  b.onTurn = undefined
  const same = async (now: string) => {
    expect(await shows()).toBe(now)
    const [x, y] = await Promise.all(cs.map((c) => c.client.direct('collab.digest' as any)))
    expect(x).toEqual(y)
  }
  opDelete(a, at(0, 1, 2, 1))
  await same('Aeta')
  opInsert(b, at(0, 2), 'XY')
  await same('AeXYta')
  a.undo()
  await same('Alpha | [t] | BeXYta')
  // at the same moment (whatever comes of it, it is the same)
  opInsert(a, at(0, 5), '!')
  opDelete(b, at(0, 3, 2, 4))
  await same('Alp!ta')
  a.undo()
  b.undo()
  await same(await shows())
})

test('an edit made while a batch of another is half applied says what of it was there', async () => {
  const { a, b, cs, shows } = await two(para('abcdef') + para('ghijkl'))
  // Pause the adapter, not the worker: remote comment writes no longer wait for the worker.
  const adapter = (cs[0].collab.session as any).adapter
  const apply = adapter.apply.bind(adapter)
  adapter.apply = async (op: { t: string }, kind: string) => {
    if (op.t === 'comment' && kind === 'remote') {
      await new Promise((r) => setTimeout(r, 3))
      expect(text(cs[0].st.blocks)).toBe('XYabcdef | ghijkl')
      opDelete(a, at(0, 3, 0, 5))
      await new Promise((r) => setTimeout(r, 3))
    }
    return apply(op, kind)
  }
  cs[1].wire.drop()
  opInsert(b, at(0, 0), 'XY')
  void cs[1].client.call('comments.set', 'A0000001', { id: 'A0000001', author: { name: 'B' }, time: '2026-12-01T10:00:00Z', text: 'note' })
  await new Promise((r) => setTimeout(r, 3))
  opInsert(b, at(1, 0), 'Z')
  cs[1].wire.connect()
  expect(await shows()).toBe('XYadef | Zghijkl')
  a.undo()
  expect(await shows()).toBe('XYabcdef | Zghijkl')
  a.redo()
  expect(await shows()).toBe('XYadef | Zghijkl')
})

test('a table someone else typed in since: its insertion is not undone, which is said once', async () => {
  const { a, b, shows } = await two(para('Alpha'))
  let said = 0
  a.onLeftOut = () => said++
  opInsert(a, at(0, 5), '!')
  a.input.sel = () => at(0, 6)
  a.insertTable(1, 2)
  await shows()
  const i = (a as any).st.blocks.findIndex((x: any) => x.t === 'tbl')
  opInsert(b, { a: { pa: `${i}.0.1.0`, o: 0 }, f: { pa: `${i}.0.1.0`, o: 0 } }, 'mine')
  const had = await shows()
  expect(had).toStartWith('Alpha! | [t]')
  a.undo()
  expect([await shows(), said]).toEqual([had, 1])
  // (the step before it is undone; the table stays)
  a.undo()
  expect([await shows(), said]).toEqual([had.replace('!', ''), 1])
})

/** pastes a table of one cell */
const pasteTable = (ed: DocxEditor, p: number, o: number) => (ed as any).pasteTable(at(p, o), [[{ paras: [{ runs: [{ t: 'text', text: 'n' }] }], colSpan: 1, rowSpan: 1 }]])

test('a table pasted at the start of a paragraph, undone after someone typed elsewhere', async () => {
  const { a, b, shows } = await two(para('One') + para('Two'))
  pasteTable(a, 1, 0)
  await shows()
  opInsert(b, at(0, 3), 'X')
  expect(await shows()).toBe('OneX | [t] | Two')
  a.undo()
  expect(await shows()).toBe('OneX | Two')
  a.redo()
  expect(await shows()).toBe('OneX | [t] | Two')
})

test('one joins two paragraphs while the other pastes a table into the first; both undo at once', async () => {
  const { a, b, lag, shows } = await two(para('One') + table([['a']]) + para('Two') + para('Three') + para('End'))
  lag[1] = 5
  opDelete(a, at(2, 3, 3, 0))
  pasteTable(b, 2, 1)
  await shows()
  a.undo()
  b.undo()
  expect(await shows()).toBe('One | [t] | Two | Three | End')
})

test('two undos at once, one takes away the paragraph the other puts its text in: the text is put back', async () => {
  const { a, b, shows } = await two(para('abcdef'))
  pasteTable(a, 0, 0)
  await shows()
  opEnter(b, at(0, 0))
  expect(await shows()).toBe(' |  | [t] | abcdef')
  b.undo()
  a.undo()
  expect(await shows()).toBe('abcdef')
})

test('a bookmark of a paragraph joined to the part after a page break stays when the break is put back', async () => {
  const marked = '<w:p><w:bookmarkStart w:id="1" w:name="bm1"/><w:r><w:t>Gamma</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
  const { a, b, cs, shows } = await two('<w:p><w:r><w:t>Pre</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>Post</w:t></w:r></w:p>' + marked)
  opDelete(a, at(0, 3, 1, 0))
  opDelete(b, at(1, 4, 2, 0))
  expect(await shows()).toBe('PrePostGamma')
  a.undo()
  expect(await shows()).toBe('Pre | PostGamma')
  const zip = await ZipArchive.open(new BlobSource((await cs[0].client.call('save')) as Blob))
  expect(await zip.text('word/document.xml')).toContain('w:name="bm1"')
})

test('an operation of a peer that is not as it should be: the step is left out, nothing breaks', async () => {
  const { a, cs, shows } = await two(para('Alpha'))
  opDelete(a, at(0, 1, 0, 3))
  await shows()
  const [log, { pid }] = [console.error, cs[0].st.blocks[0]]
  console.error = () => {}
  try {
    void cs[1].collab.session.submit({ t: 'text', pid, at: 1, del: 0, ins: [{ t: 'text' }] }).catch(() => {})
    await new Promise((r) => setTimeout(r, 20))
    let said = 0
    a.onLeftOut = () => said++
    a.undo()
    expect(said).toBe(1)
  } finally {
    console.error = log
  }
})

test('text a merge had left there, taken out again and brought back: the undo of the step before does not bring it a second time', async () => {
  const { a, b, cs, lag, shows } = await two(['PA', 'PB', 'PC', 'PD'].map((t) => para(t)).join(''))
  lag[1] = 20
  opDelete(a, at(1, 1, 3, 1))
  opInsert(b, at(3, 2), '!')
  await new Promise((r) => setTimeout(r, 1))
  // (sent once the '!' is back, and there before it: the undo)
  opDelete(b, at(0, 1, 2, 1))
  await new Promise((r) => setTimeout(r, 30))
  a.undo()
  // (as the merge has it, before the deletion looks again)
  for (let i = 0; i < 1000 && text(cs[1].st.blocks) !== 'PB | PC | PD!'; i++) await new Promise((r) => setTimeout(r, 1))
  opDelete(b, at(0, 1, 1, 1))
  b.undo()
  b.undo()
  expect(await shows()).toBe('PA | PB | PC | PD!')
})

test('collaboration closed with the document still open: undo and redo go on, and share nothing', async () => {
  const { a, b, cs, shows } = await two(para('abc'))
  opInsert(a, at(0, 1), 'X')
  await shows()
  opInsert(b, at(0, 4), 'Y')
  expect(await shows()).toBe('aXbcY')
  cs[0].collab.close()
  a.undo()
  expect(text(cs[0].st.blocks)).toBe('abcY')
  a.redo()
  expect(text(cs[0].st.blocks)).toBe('aXbcY')
  expect(cs[0].collab.pending).toBe(0)
})

test("a step the room's log has no more: left out with all before it, which is said once, where someone else changed anything since", async () => {
  for (const size of [1, 2]) {
    const { a, b, cs, shows } = await two(para('abcd') + para('efgh') + para('i'))
    for (const c of cs) (c.collab.session as any).opts.logWindow = size
    const said: boolean[] = []
    a.onLeftOut = (old) => said.push(old)
    opDelete(a, at(1, 1, 1, 3))
    await shows()
    opDelete(a, at(0, 1, 0, 3))
    opDelete(b, at(0, 1, 0, 2))
    await shows()
    for (const t of ['!', '?']) {
      opInsert(b, at(2, 0), t)
      await shows()
    }
    // (what b deleted too would come back)
    a.undo()
    expect([await shows(), a.canUndo, a.canRedo]).toEqual(['ad | eh | ?!i', false, false])
    a.undo()
    expect(await shows()).toBe('ad | eh | ?!i')
    // (those made since go on as ever)
    opInsert(a, at(1, 1), 'X')
    for (let i = 0; i < 3; i++) (opInsert(a, at(2, i), 'z'), await shows())
    for (let i = 0; i < 4; i++) a.undo()
    expect(await shows()).toBe('ad | eh | ?!i')
    for (let i = 0; i < 4; i++) a.redo()
    expect(await shows()).toBe('ad | eXh | zzz?!i')
    expect(said).toEqual([true])
  }
})

test("alone in a room: undo and redo go on past the log's end, also once the other is gone", async () => {
  const { a, b, cs, shows } = await two(para('ab') + para('c'))
  ;(cs[0].collab.session as any).opts.logWindow = 2
  let said = 0
  a.onLeftOut = () => said++
  const type = async (n: number) => {
    for (let i = 0; i < n; i++) (opInsert(a, at(i % 2, 0), 'x'), await shows())
  }
  const all = async (turn: 'undo' | 'redo', n: number) => {
    for (let i = 0; i < n; i++) (a[turn](), await shows())
    return [await shows(), said]
  }
  await type(8)
  expect(await all('undo', 8)).toEqual(['ab | c', 0])
  expect(await all('redo', 8)).toEqual(['xxxxab | xxxxc', 0])
  opInsert(b, at(0, 0), 'Y')
  await shows()
  cs[1].collab.close()
  cs.pop()
  await type(8)
  expect(await all('undo', 8)).toEqual(['Yxxxxab | xxxxc', 0])
  // (the next is from before what b did: it stays, and those after it come back)
  expect(await all('undo', 1)).toEqual(['Yxxxxab | xxxxc', 1])
  expect(await all('redo', 8)).toEqual(['xxxxYxxxxab | xxxxxxxxc', 1])
})

test('a step the log has no more, of a paragraph joined to one someone else typed in: left out once the join is undone', async () => {
  const { a, b, cs, shows } = await two(para('abcd') + para('efgh') + para('i'))
  for (const c of cs) (c.collab.session as any).opts.logWindow = 2
  opDelete(a, at(1, 1, 1, 3))
  await shows()
  opDelete(a, at(0, 4, 1, 0))
  await shows()
  opInsert(b, at(0, 5), 'XY')
  expect(await shows()).toBe('abcdeXYh | i')
  a.undo()
  expect(await shows()).toBe('abcd | eXYh | i')
  a.undo()
  expect(await shows()).toBe('abcd | eXYh | i')
})

test('two undos of the same at once, one among many edits made offline: what both took out stays out', async () => {
  const { a, b, cs, shows } = await two(para('abc') + para('d'))
  cs[1].wire.drop()
  opDelete(a, at(0, 1, 0, 2))
  opDelete(b, at(0, 1, 0, 2))
  b.undo()
  for (let i = 0; i < 1100; i++) (i % 2 ? opDelete(b, at(1, 0, 1, 1)) : opInsert(b, at(1, 0), 'x'))
  cs[1].wire.connect()
  expect(await shows()).toBe('ac | d')
  // (and the names of those edits are not kept for ever)
  expect((cs[1].collab.session as any).adapter.author.raced.size).toBe(0)
}, 20000)

test('many edits made offline: what waits is not gone through again for each of them', async () => {
  const { a, b, cs, shows } = await two(para('abc') + para('d'))
  cs[1].wire.drop()
  opInsert(a, at(0, 0), 'x')
  for (let i = 0; i < 300; i++) opInsert(b, at(1, i), 'y')
  const { session } = cs[1].collab
  const waiting = session.waiting.bind(session)
  let asked = 0
  session.waiting = () => (asked++, waiting())
  cs[1].wire.connect()
  expect(await shows()).toBe('xabc | ' + 'y'.repeat(300) + 'd')
  expect(asked).toBeLessThan(10)
})

test("edits made offline that crossed another's undo: looked at together, also where the step is from before a snapshot", async () => {
  for (const late of [false, true]) {
    const { a, cs, join, snapshot, shows } = await two(para('abc') + para('d'))
    opDelete(a, at(0, 1, 0, 2))
    await shows()
    const c = late ? await join(await snapshot()) : cs[1]
    await shows()
    c.wire.drop()
    a.undo()
    for (let i = 0; i < 300; i++) opInsert(c.ed, at(i % 2, 0), 'y')
    const { session } = c.collab
    const applied = session.applied.bind(session)
    let asked = 0
    session.applied = () => (asked++, applied())
    c.wire.connect()
    expect(await shows()).toBe('y'.repeat(150) + 'abc | ' + 'y'.repeat(150) + 'd')
    expect(asked).toBeLessThan(10)
  }
})

test('typing that never pauses: a step ends after a thousand keys', async () => {
  const { a, shows } = await two(para('ab'))
  for (let i = 0; i < 1005; i++) opInsert(a, at(0, i), 'x', { label: 'type' })
  await shows()
  expect((a as any).history.map((e: any) => e.ids.length)).toEqual([1000, 5])
  a.undo()
  a.undo()
  expect(await shows()).toBe('ab')
})

test('typed at the same moment in text another typed over and split after: back in its place when both are undone', async () => {
  const { a, b, shows } = await two(para('abcd'))
  opInsert(a, at(0, 1, 0, 4), 'X')
  opEnter(a, at(0, 2))
  opInsert(b, at(0, 2), 'Y')
  expect(await shows()).toBe('aXY | ')
  a.undo()
  expect(await shows()).toBe('aXY')
  a.undo()
  expect(await shows()).toBe('abYcd')
})

test('collaboration started again while an undo waits that crossed the same undo of another: what is left to do is done', async () => {
  const { a, b, cs, hub, shows } = await two(para('abc'))
  const c = cs[1]
  c.wire.drop()
  opDelete(a, at(0, 1, 0, 2))
  opDelete(b, at(0, 1, 0, 2))
  b.undo()
  const send = c.wire.send.bind(c.wire)
  c.wire.send = (m) => (m.t === 'ops' ? undefined : send(m))
  c.wire.connect()
  while (c.collab.session.rev < 1) await new Promise((r) => setTimeout(r, 1))
  c.collab.close()
  c.wire = new MemoryTransport(hub, () => 0)
  Object.assign(c, { collab: startCollab(c.client, { transport: c.wire, room: 'd', user: { name: 'B' } }) })
  expect(await shows()).toBe('ac')
})

/** the room's log goes back one batch only: `mine` is a step of A, `theirs` what B does then, and A undoes */
async function evicted(body: string, mine: (a: DocxEditor, shows: () => Promise<string>) => unknown, theirs: (b: DocxEditor, shows: () => Promise<string>) => unknown, turn: 'undo' | 'redo' = 'undo') {
  const { a, b, cs, shows } = await two(body)
  for (const c of cs) (c.collab.session as any).opts.logWindow = 1
  let said = 0
  a.onLeftOut = () => said++
  await mine(a, shows)
  await shows()
  await theirs(b, shows)
  await shows()
  a[turn]()
  await shows()
  const cells = (c: Copy) => c.st.blocks.map((x: any) => (x.t === 'tbl' ? `[${x.rows.map((r: any) => r.cells.map((y: any) => text(y.blocks)).join(',')).join('/')}]` : text([x]) || (x.runs.length ? '#' : ''))).join(' | ')
  expect(cells(cs[1])).toBe(cells(cs[0]))
  return [cells(cs[0]), said]
}
const inCell = (bi: number, o: number) => ({ a: { pa: `${bi}.0.0.0`, o }, f: { pa: `${bi}.0.0.0`, o } })
const putTable = (a: DocxEditor) => ((a.input.sel = () => at(0, 1)), a.insertTable(1, 1))
const without = (bi: number) => async (a: DocxEditor, shows: () => Promise<string>) => {
  a.replaceBlocks(bi, 1, [], null)
  await shows()
  a.undo()
}

test("a step the log has no more: someone else's change since is never undone with it, whatever it is and wherever", async () => {
  const [body, type] = [para('abc') + table([['t', 'u']]) + para('d'), (a: DocxEditor) => opInsert(a, at(0, 1), 'X')]
  // an empty table taken away, back, and typed in; one put in, and typed in, or beside it
  expect(await evicted(para('a') + table([['']]) + para('b'), without(1), (b) => opInsert(b, inCell(1, 0), 'Y'), 'redo')).toEqual(['a | [Y] | b', 1])
  expect(await evicted(para('a') + para('b'), putTable, (b) => opInsert(b, inCell(1, 0), 'Y'))).toEqual(['a | [Y] | b', 1])
  expect(await evicted(para('a') + para('b'), putTable, (b) => opInsert(b, at(0, 1), 'Y'))).toEqual(['aY | [] | b', 1])
  // … and a row added, and typed in
  const row = async (b: DocxEditor, shows: () => Promise<string>) => {
    b.input.sel = () => inCell(1, 0)
    b.tableOp('rowBelow')
    await shows()
    opInsert(b, { a: { pa: '1.1.0.0', o: 0 }, f: { pa: '1.1.0.0', o: 0 } }, 'Y')
  }
  expect(await evicted(para('a') + para('b'), putTable, row)).toEqual(['a | [/Y] | b', 1])
  expect(await evicted(para('a') + table([['t']]) + para('b'), without(1), row, 'redo')).toEqual(['a | [t/Y] | b', 1])
  // an empty paragraph taken away
  expect(await evicted(para('a') + para('') + para('b'), (a) => opDelete(a, at(0, 1, 1, 0)), (b) => opInsert(b, at(0, 1), 'Y'))).toEqual(['aY | b', 1])
  // the same text typed again, of which someone else took out a letter
  expect(await evicted(para('abc'), (a) => opInsert(a, at(0, 0, 0, 3), 'abc'), (b) => opDelete(b, at(0, 1, 0, 2)))).toEqual(['ac', 1])
  // the table beside the paragraph taken away, or typed in
  expect(await evicted(body, type, (b) => b.replaceBlocks(1, 1, [], null))).toEqual(['aXbc | d', 1])
  expect(await evicted(body, type, (b) => opInsert(b, inCell(1, 0), 'Y'))).toEqual(['aXbc | [Yt,u] | d', 1])
  // … or taken away and put back: nothing of it is to be seen
  expect(await evicted(body, type, async (b, shows) => (b.replaceBlocks(1, 1, [], null), await shows(), b.undo()))).toEqual(['aXbc | [t,u] | d', 1])
  // a step of several parts, all of it
  const drop = async (a: DocxEditor, shows: () => Promise<string>) => {
    a.tracking = true
    for (const i of [0, 2]) (opInsert(a, at(i, 1), 'X'), await shows())
    a.tracking = false
    a.review(false, true)
    expect((a as any).history.at(-1).group.length).toBe(2)
  }
  expect(await evicted(para('q') + para('m') + para('r'), drop, (b) => opInsert(b, at(1, 0), 'Y'))).toEqual(['q | Ym | r', 1])
})

test("someone takes back a step the log has no more: a step it has is left out only where that was in its paragraphs", async () => {
  // a letter, and a table someone else adds a row to and types in, or nobody
  for (const how of ['type', 'table', 'same'] as const) {
    const { a, b, cs, shows } = await two(para('abc') + para('d') + para('z'))
    let said = 0
    a.onLeftOut = () => said++
    opInsert(b, at(how === 'same' ? 0 : 1, 1), 'X')
    await shows()
    if (how === 'table') putTable(a)
    else opInsert(a, at(0, 1), 'A')
    await shows()
    b.undo()
    await shows()
    if (how === 'table') {
      b.input.sel = () => inCell(1, 0)
      b.tableOp('rowBelow')
      await shows()
      opInsert(b, { a: { pa: '1.1.0.0', o: 0 }, f: { pa: '1.1.0.0', o: 0 } }, 'Y')
    } else opInsert(b, at(2, 0), 'Y')
    const was = await shows()
    // (all but the first)
    const { session } = cs[0].collab
    ;(session as any).log.shift()
    a.undo()
    expect([await shows(), said]).toEqual(how === 'type' ? ['abc | d | Yz', 0] : [was, 1])
  }
})

test('someone takes back what lies in text another deleted, and nothing is to be seen of it: that deletion, past the log, does not bring it', async () => {
  const { a, b, cs, shows } = await two(para('aab'))
  for (const c of cs) (c.collab.session as any).opts.logWindow = 2
  let said = 0
  a.onLeftOut = () => said++
  opInsert(b, at(0, 1), 'X')
  await shows()
  opDelete(a, at(0, 0, 0, 2))
  await shows()
  b.undo()
  expect(await shows()).toBe('ab')
  a.undo()
  expect([await shows(), said]).toEqual(['ab', 1])
})

test('someone takes back what lies in text another deleted, and that text had gone to another paragraph: not brought back either', async () => {
  const { a, b, cs, shows } = await two(para('ab') + para('cd'))
  for (const c of cs) (c.collab.session as any).opts.logWindow = 3
  let said = 0
  a.onLeftOut = () => said++
  opInsert(b, at(1, 0), 'X')
  await shows()
  opDelete(a, at(0, 2, 1, 0))
  await shows()
  opDelete(a, at(0, 1, 0, 3))
  await shows()
  b.undo()
  expect(await shows()).toBe('acd')
  a.undo()
  expect([await shows(), said]).toEqual(['acd', 1])
})

test('a change of blocks, past the log, under a step the log took back: left out, and no text is lost', async () => {
  const { a, b, cs, shows } = await two(para('aa') + table([['t']]) + para('ab') + para('z'))
  for (const c of cs) (c.collab.session as any).opts.logWindow = 3
  let said = 0
  a.onLeftOut = () => said++
  // (over the table: the paragraphs around it become one)
  opDelete(a, at(0, 1, 2, 1))
  await shows()
  opInsert(a, at(0, 0, 0, 1), 'C')
  await shows()
  opInsert(b, at(1, 1), 'Y')
  expect(await shows()).toBe('Cb | zY')
  a.undo()
  expect(await shows()).toBe('ab | zY')
  a.undo()
  expect([await shows(), said]).toEqual(['ab | zY', 1])
})

test("only the own undo and redo since a step the log has no more: it is undone, also what they wrote anew", async () => {
  const { a, b, cs, shows } = await two(para('aa') + table([['t']]) + para('ab') + para('z'))
  ;(cs[0].collab.session as any).opts.logWindow = 6
  let said = 0
  a.onLeftOut = () => said++
  const turns = async (...all: ('undo' | 'redo')[]) => {
    for (const t of all) (a[t](), await shows())
    return [await shows(), said]
  }
  opInsert(a, at(0, 0), 'P')
  await shows()
  opInsert(b, at(3, 1), 'Y')
  await shows()
  // (over the table: the paragraphs around it become one)
  opDelete(a, at(0, 2, 2, 1))
  expect(await shows()).toBe('Pab | zY')
  // (the first is worked out from the log)
  expect(await turns('undo', 'undo', 'redo', 'redo')).toEqual(['Pab | zY', 0])
  for (let i = 0; i < 6; i++) (opInsert(a, at(1, 0), 'w'), await shows())
  await turns(...Array(6).fill('undo'))
  expect(await turns('undo')).toEqual(['Paa | [t] | ab | zY', 0])
  expect(await turns('redo')).toEqual(['Pab | zY', 0])
})

test('two take away the same table at the same moment, and the log has only the later one: it does not come back', async () => {
  const { a, b, cs, shows } = await two(para('a') + table([['t']]) + para('b') + para('z'))
  ;(cs[0].collab.session as any).opts.logWindow = 2
  let said = 0
  a.onLeftOut = () => said++
  for (const ed of [b, a]) opDelete(ed, at(0, 1, 2, 1))
  expect(await shows()).toBe('a | z')
  opInsert(b, at(1, 0), 'Y')
  await shows()
  a.undo()
  expect([await shows(), said]).toEqual(['a | Yz', 1])
})

test("a step whose first operation the log has no more, done again from what the editor knows: the one after it knows its paragraph", async () => {
  const { a, b, cs, shows } = await two(para('aa') + table([['t']]) + para('ab'))
  ;(cs[0].collab.session as any).opts.logWindow = 12
  const turns = async (...all: ('undo' | 'redo')[]) => {
    for (const t of all) (a[t](), await shows())
    return shows()
  }
  opInsert(a, at(0, 2), 'A')
  await shows()
  opInsert(b, at(0, 3), 'B')
  await shows()
  opInsert(a, at(0, 0, 0, 1), 'C')
  await shows()
  opDelete(a, at(0, 2, 0, 3))
  await shows()
  expect(await turns('undo', 'undo', 'redo', 'undo', 'undo', 'redo', 'redo', 'redo', 'undo')).toBe('CaAB | [t] | ab')
  opDelete(a, at(0, 2, 2, 0))
  expect(await shows()).toBe('Caab')
  expect(await turns('undo', 'undo')).toBe('aaAB | [t] | ab')
  expect(await turns('redo', 'redo')).toBe('Caab')
})

test("a step the log has, made before an own operation it has no more was back from the room: undone", async () => {
  const { a, b, cs, shows } = await two(para('abc') + para('d') + para('z'))
  ;(cs[0].collab.session as any).opts.logWindow = 2
  let said = 0
  a.onLeftOut = () => said++
  opInsert(a, at(1, 0), 'P')
  await cs[0].collab.session.idle()
  opInsert(a, at(0, 1), 'X')
  await shows()
  opInsert(b, at(2, 0), 'y')
  await shows()
  // (made before this copy had the number of the first)
  expect((cs[0].collab.session as any).log[0].ops[0].saw.rev).toBe(0)
  a.undo()
  expect([await shows(), said]).toEqual(['abc | Pd | yz', 0])
})

test('a step left out after another edit is said again', async () => {
  const { a, b, shows } = await two(para('abc') + para('d'))
  const said: boolean[] = []
  a.onLeftOut = (old) => said.push(old)
  for (const n of [1, 2]) {
    putTable(a)
    await shows()
    opInsert(b, inCell(1, 0), 'Y')
    await shows()
    a.undo()
    await shows()
    expect(said.length).toBe(n)
  }
})

test("collaboration closed: a step its log had no more is left out where someone else changed anything since", async () => {
  const { a, b, cs, shows } = await two(para('abc') + para('d'))
  ;(cs[0].collab.session as any).opts.logWindow = 2
  const said: boolean[] = []
  a.onLeftOut = (old) => said.push(old)
  putTable(a)
  await shows()
  opInsert(b, inCell(1, 0), 'Y')
  await shows()
  opInsert(a, at(0, 1), 'X')
  await shows()
  opInsert(b, at(3, 1), 'Z')
  const was = await shows()
  cs[0].collab.close()
  a.undo()
  expect(text(cs[0].st.blocks)).toBe(was.replace('X', ''))
  a.undo()
  expect([text(cs[0].st.blocks), said]).toEqual([was.replace('X', ''), [true]])
})

test('the log is the same in every copy, whatever the steps it names go on to be', async () => {
  const { a, b, cs, hub, shows } = await two(para('abc') + table([['t']]) + para('d'))
  const type = (o: number, t: string) => opInsert(a, at(0, o), t, { label: 'type' })
  const said = (log: { ops: unknown[] }[]) => log.map((e) => e.ops)
  const same = async () => {
    await shows()
    const room = JSON.parse(JSON.stringify(said(hub.rooms.get('d')!.log)))
    for (const c of cs) expect(JSON.parse(JSON.stringify(said(c.collab.session.context())))).toEqual(room)
  }
  // (the editor's own undo and redo, and typing that goes on in the step)
  type(1, 'X')
  await same()
  a.undo()
  a.redo()
  await same()
  type(2, 'Z')
  await same()
  // (worked out from the log)
  opInsert(b, at(0, 0), 'Y')
  await same()
  a.undo()
  a.redo()
  await same()
  type(4, 'W')
  await same()
  opDelete(a, at(0, 2, 2, 0))
  a.undo()
  b.undo()
  await same()
})

test('a step past the end of the log, with only own undo and redo since: also after closing, own text stays', async () => {
  const { a, b, cs, shows } = await two(para('a') + table([['t']]) + para('ab') + para('z'))
  ;(cs[0].collab.session as any).opts.logWindow = 7
  opInsert(a, at(0, 1), 'XY')
  await shows()
  opInsert(b, at(3, 1), 'Y')
  await shows()
  opDelete(a, at(0, 2, 2, 1))
  await shows()
  for (const m of ['undo', 'undo', 'redo', 'redo'] as const) (a[m](), await shows())
  opInsert(a, at(1, 0), 'w')
  await shows()
  for (let i = 0; i < 5; i++) for (const m of ['undo', 'redo'] as const) (a[m](), await shows())
  a.undo()
  expect(await shows()).toBe('aXb | zY')
  cs[0].collab.close()
  a.undo()
  expect(text(cs[0].st.blocks)).toBe('aXY | [t] | ab | zY')
})

test('redo leaves out a step past the end of the log, not the later ones', async () => {
  const { a, b, cs, shows } = await two(para('abc') + para('d') + para('z'))
  const said: boolean[] = []
  a.onLeftOut = (old) => said.push(old)
  ;(cs[0].collab.session as any).opts.logWindow = 4
  opInsert(a, at(1, 0), 'P')
  await shows()
  opInsert(b, at(2, 0), 'y')
  await shows()
  opInsert(a, at(0, 1), 'X')
  await shows()
  a.undo()
  await shows()
  a.undo()
  expect(await shows()).toBe('abc | d | yz')
  a.redo()
  expect([await shows(), said]).toEqual(['abc | d | yz', [true]])
  a.redo()
  expect([await shows(), said]).toEqual(['aXbc | d | yz', [true]])
  a.undo()
  expect(await shows()).toBe('abc | d | yz')
})

test('after a redo left out, a deletion over a table is not redone over text it did not know', async () => {
  for (const close of [false, true]) {
    const { a, b, cs, shows } = await two(para('abc') + table([['t']]) + para('def') + para('z'))
    ;(cs[0].collab.session as any).opts.logWindow = 4
    opInsert(a, at(0, 1), 'X')
    await shows()
    opInsert(b, at(2, 2), 'Y')
    await shows()
    opDelete(a, { a: { pa: '0', o: 3 }, f: { pa: '2', o: 1 } })
    await shows()
    a.undo()
    await shows()
    a.undo()
    const was = await shows()
    a.redo()
    expect(await shows()).toBe(was)
    if (close) cs[0].collab.close()
    a.redo()
    if (close) expect(cs[0].st.blocks.map((x: any) => (x.t === 'p' ? x.runs.map((r: any) => r.text).join('') : 'T')).join(' | ')).toBe('abc | T | deYf | z')
    else expect(await shows()).toBe(was)
  }
})

test('after a redo left out, the steps after it do not go by letters that look like theirs', async () => {
  const { a, b, cs, shows } = await two(para('ab'))
  ;(cs[0].collab.session as any).opts.logWindow = 4
  opInsert(a, at(0, 1), 'X')
  await shows()
  opInsert(b, at(0, 2), 'X')
  await shows()
  opInsert(a, { a: { pa: '0', o: 1 }, f: { pa: '0', o: 2 } }, 'W')
  expect(await shows()).toBe('aWXb')
  for (const m of ['undo', 'undo', 'redo', 'redo', 'undo'] as const) {
    a[m]()
    await shows()
  }
  // (the X that is left is not ours)
  expect(await shows()).toBe('aXb')
})
