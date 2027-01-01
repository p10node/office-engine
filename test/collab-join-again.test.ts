/** A session closed and started again on the document that is still open (#513) */
import { afterEach, describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { wordDocx } from './comments-builder'
import { bareDocx, para } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const REFUSED = /changed while it was not connected/

const open: { client: DocumentClient; collab: Collab }[] = []
afterEach(() => {
  for (const x of open.splice(0)) {
    x.collab?.close()
    x.client.destroy()
  }
})

async function person(hub: CollabHub, src: Blob, name: string, from: { base?: number; held?: true } = {}) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  let ed: DocxEditor | undefined
  if (client.kind === 'docx') {
    client.on('docx:blocks', (b) => st.blocks.push(...b))
    await client.call('docx.start')
    ed = new DocxEditor(client, st, () => {})
    registerHost(client, 'docx', { editor: ed, st })
  }
  const wire = { ms: 1 }
  const start = (room = 'r', user = name) => startCollab(client, { transport: new MemoryTransport(hub, () => wire.ms), room, user: { name: user }, base: from.base })
  const x = { client, st, ed: ed!, wire, start, begin: () => (x.collab = start()), collab: undefined as unknown as Collab }
  if (!from.held) x.begin()
  open.push(x)
  return x
}
type Person = Awaited<ReturnType<typeof person>>

async function settle(...ps: Person[]) {
  let quiet = 0
  for (let i = 0; i < 800; i++) {
    await sleep(2)
    await Promise.all(ps.map((p) => p.collab.session.idle()))
    quiet = ps.every((p) => p.collab.status === 'live' && p.collab.pending === 0 && !p.ed?.busy) && new Set(ps.map((p) => p.collab.session.rev)).size === 1 ? quiet + 1 : 0
    if (quiet > 1) return
  }
  throw new Error(`did not settle: ${ps.map((p) => `${p.collab.status} ${p.collab.session.error ?? ''}`)}`)
}
/** the status once the session has begun or was refused */
async function outcome(p: Person) {
  for (let i = 0; i < 400 && p.collab.status !== 'live' && p.collab.status !== 'error'; i++) await sleep(2)
  return p.collab.status === 'error' ? p.collab.session.error : p.collab.status
}

const text = (p: Person) => p.st.blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : b.t)).join('|')
const at = (o: number): Sel => ({ a: { pa: '0', o }, f: { pa: '0', o } })
const digest = (p: Person) => p.client.direct('collab.digest')

/** both have `aXbcY` */
async function pair() {
  const hub = new CollabHub()
  const src = await bareDocx(para('abc'))
  const [a, b] = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
  await settle(a, b)
  opInsert(a.ed, at(1), 'X')
  await settle(a, b)
  opInsert(b.ed, at(4), 'Y')
  await settle(a, b)
  expect([text(a), text(b)]).toEqual(['aXbcY', 'aXbcY'])
  return { hub, src, a, b }
}

describe('a session closed and started again on the same open document (#513)', () => {
  test('nothing was changed in between: it goes on', async () => {
    const { a, b } = await pair()
    a.collab.close()
    opInsert(b.ed, at(5), 'Z')
    await sleep(20)
    a.collab = a.start()
    await settle(a, b)
    opInsert(a.ed, at(0), 'W')
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['WaXbcYZ', 'WaXbcYZ'])
    expect(await digest(a)).toBe(await digest(b))
  })

  for (const [name, change] of [
    ['undo', (a: Person) => a.ed.undo()],
    ['typing', (a: Person) => opInsert(a.ed, at(0), 'Q')],
    ['a comment', (a: Person) => void a.client.call('comments.set', '000000A1', { id: '000000A1', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'n' })],
    ['the page', (a: Person) => void a.client.call('docx.page', { ml: 40 })],
  ] as const)
    test(`${name} in between: joining is refused, and says so`, async () => {
      const { a, b } = await pair()
      a.collab.close()
      await sleep(5)
      change(a)
      const mine = text(a)
      a.collab = a.start()
      expect(await outcome(a)).toMatch(REFUSED)
      // (and so is the next try)
      a.collab.close()
      a.collab = a.start()
      expect(await outcome(a)).toMatch(REFUSED)
      opInsert(b.ed, at(0), 'Z')
      await settle(b)
      expect([text(a), text(b)]).toEqual([mine, 'ZaXbcY'])
    })

  test('typed just before it is closed: that is sent, and is no change made in between', async () => {
    const { a, b } = await pair()
    opInsert(a.ed, at(0), 'Q')
    a.collab.close()
    await sleep(30)
    a.collab = a.start()
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['QaXbcY', 'QaXbcY'])
  })

  test('a batch of somebody else is still being applied when it is closed: no change of one`s own', async () => {
    const { a, b } = await pair()
    b.wire.ms = 0
    opInsert(b.ed, at(0), 'Z')
    for (let i = 0; i < 6; i++) {
      await sleep(i % 2)
      a.collab.close()
      a.collab = a.start()
    }
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['ZaXbcY', 'ZaXbcY'])
  })

  test('typed at once after it is started again, before it goes on: that is sent', async () => {
    const { a, b } = await pair()
    a.collab.close()
    a.collab = a.start()
    opInsert(a.ed, at(0), 'Q')
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['QaXbcY', 'QaXbcY'])
  })

  test('closed and started twice and three times without waiting', async () => {
    for (const times of [2, 3]) {
      const { a, b } = await pair()
      for (let i = 0; i < times; i++) {
        a.collab.close()
        a.collab = a.start()
      }
      await settle(a, b)
      expect([text(a), text(b)]).toEqual(['aXbcY', 'aXbcY'])
      opInsert(a.ed, at(1), 'Q')
      await settle(a, b)
      expect([text(a), text(b)]).toEqual(['aQXbcY', 'aQXbcY'])
      expect(await digest(a)).toBe(await digest(b))
    }
  })

  test('with a letter on its way: it is sent once', async () => {
    const { a, b } = await pair()
    a.wire.ms = 20
    opInsert(a.ed, at(0), 'Q')
    for (let i = 0; i < 2; i++) {
      a.collab.close()
      a.collab = a.start()
    }
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['QaXbcY', 'QaXbcY'])
  })

  test('the last of them names another room: refused', async () => {
    const { a } = await pair()
    a.collab.close()
    a.collab = a.start()
    a.collab.close()
    a.collab = a.start('other')
    expect(await outcome(a)).toMatch(/another shared document/)
    expect(text(a)).toBe('aXbcY')
  })

  test('typed between two of them: refused', async () => {
    const { a } = await pair()
    a.collab.close()
    a.collab = a.start()
    opInsert(a.ed, at(0), 'Q')
    a.collab.close()
    a.collab = a.start()
    expect(await outcome(a)).toMatch(REFUSED)
  })

  test('closed twice: what was typed between the two is not lost sight of, and a session started since goes on', async () => {
    const { a, b } = await pair()
    const first = a.collab
    first.close()
    opInsert(a.ed, at(0), 'Q')
    first.close()
    a.collab = a.start()
    expect(await outcome(a)).toMatch(REFUSED)
    const again = b.collab
    again.close()
    b.collab = b.start()
    again.close()
    await settle(b)
    // (its calls still go to the room)
    const rev = b.collab.session.rev
    await b.client.call('docx.page', { ml: 40 })
    await settle(b)
    expect(b.collab.session.rev).toBe(rev + 1)
  })

  test('typed in between and taken back by hand, or by undo: that is no change, also after a refusal', async () => {
    const { a, b } = await pair()
    a.collab.close()
    opInsert(a.ed, at(0), 'Q')
    a.collab = a.start()
    expect(await outcome(a)).toMatch(REFUSED)
    a.collab.close()
    opDelete(a.ed, { a: { pa: '0', o: 0 }, f: { pa: '0', o: 1 } })
    expect(text(a)).toBe('aXbcY')
    a.collab = a.start()
    await settle(a, b)
    a.collab.close()
    opInsert(a.ed, at(2), 'R')
    a.ed.undo()
    a.collab = a.start()
    await settle(a, b)
    opInsert(a.ed, at(5), 'Z')
    await settle(a, b)
    expect([text(a), text(b)]).toEqual(['aXbcYZ', 'aXbcYZ'])
    expect(await digest(a)).toBe(await digest(b))
  })

  test('a paragraph taken away and typed anew: it reads the same, and is another one for the room', async () => {
    const hub = new CollabHub()
    const src = await bareDocx(para('one') + para('two') + para('three'))
    const [a, b] = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
    await settle(a, b)
    a.collab.close()
    opDelete(a.ed, { a: { pa: '0', o: 3 }, f: { pa: '1', o: 3 } })
    opEnter(a.ed, { a: { pa: '0', o: 3 }, f: { pa: '0', o: 3 } })
    opInsert(a.ed, { a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } }, 'two')
    expect(text(a)).toBe('one|two|three')
    a.collab = a.start()
    expect(await outcome(a)).toMatch(REFUSED)
  })

  test('closed and started again before the document is shown: it joins once it is, and calls are answered meanwhile', async () => {
    const hub = new CollabHub()
    const src = await bareDocx(para('abc'))
    const b = await person(hub, src, 'Bob')
    await settle(b)
    opInsert(b.ed, at(0), 'Z')
    const client = await DocumentClient.open(src, { worker: false })
    const start = () => startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: 'Ann' } })
    start().close()
    await client.call('docx.image', new Uint8Array([137, 80, 78, 71]).buffer, 'png')
    const collab = start()
    await sleep(20)
    const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (x) => st.blocks.push(...x))
    await client.call('docx.start')
    const ed = new DocxEditor(client, st, () => {})
    registerHost(client, 'docx', { editor: ed, st })
    const a: Person = { ...b, client, st, ed, collab }
    open.push(a)
    expect(await outcome(a)).toBe('live')
    expect(text(a)).toBe('Zabc')
  })

  test('the worker is asked past the editor: noticed too', async () => {
    const { a } = await pair()
    a.collab.close()
    void a.client.direct('docx.page', { ml: 40 })
    await sleep(0)
    a.collab = a.start()
    expect(await outcome(a)).toMatch(REFUSED)
  })
})

describe('closed while the session waits for the view (#513)', () => {
  const inTime = <T>(what: string, p: Promise<T>) => Promise.race([p, new Promise<never>((_, no) => setTimeout(() => no(new Error(`${what} hangs`)), 2000))])
  const slides = async () => {
    const hub = new CollabHub()
    const src = new File([await Bun.file(`${import.meta.dir}/../playground/public/samples/sample.pptx`).arrayBuffer()], 'a.pptx')
    const [a, b] = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
    await settle(a, b)
    const sid = (await a.client.call('pptx.slide', 0)).els.flatMap((e) => (e.t === 'shape' && e.text && e.sid !== undefined ? [e.sid] : []))[0]
    const write = (text: string) => a.client.call('pptx.setText', 0, sid, [{ runs: [{ t: 'text', text }] }] as never)
    return { a, b, write }
  }

  for (const again of [false, true])
    test(`slides: text on its way is written in two parts, and it is closed between them${again ? ', and started again at once' : ''}: nothing waits for good`, async () => {
      const { a, b, write } = await slides()
      const wrote: string[] = []
      const flushed = new Promise<void>((done) => {
        const off = registerHost(a.client, 'pptx', {
          endEditing() {},
          async flushText() {
            off()
            await write('one').then(() => wrote.push('one'))
            a.collab.close()
            if (again) a.collab = a.start()
            // (a session that has not begun takes no edit: the editor keeps the text, and writes it later)
            await write('two').then(() => wrote.push('two'), () => {})
            done()
          },
        })
      })
      await b.client.call('pptx.slides', { op: 'add', after: -1 })
      await inTime('the text', flushed)
      // (a save writes the text first, and waits for that)
      await inTime('a save', a.client.call('save'))
      expect(wrote).toEqual(again ? ['one'] : ['one', 'two'])
      if (!again) a.collab = a.start()
      // (what was written without a session is no operation)
      expect(await inTime('joining', outcome(a))).toEqual(again ? 'live' : expect.stringMatching(REFUSED))
      if (!again) return
      await settle(a, b)
      expect(await digest(a)).toBe(await digest(b))
    })

  test('slides: closed while others` batches are applied: a call goes to the slide it was made for', async () => {
    const { a, b, write } = await slides()
    // (the engine takes its time for the first of them)
    const direct = a.client.direct.bind(a.client) as (m: string, ...x: unknown[]) => Promise<unknown>
    const busy = new Promise<void>((begun) => {
      a.client.direct = (async (m: string, ...x: unknown[]) => {
        if (m === 'collab.pptx.apply') (begun(), await sleep(60))
        return direct(m, ...x)
      }) as never
    })
    await b.client.call('pptx.slides', { op: 'add', after: -1 })
    await busy
    a.collab.close()
    const at = a.client.info.pptx!.slides.length
    await inTime('the text', write('mine'))
    await a.collab.session.idle()
    a.collab = a.start()
    expect(await inTime('joining', outcome(a))).toMatch(REFUSED)
    const all = await Promise.all(a.client.info.pptx!.slides.map((_, i) => a.client.call('pptx.slide', i)))
    expect(JSON.stringify(all[all.length - at])).toContain('mine')
  })

  test('slides: closed at any point of a slide being moved: whoever asked is told', async () => {
    const { a } = await slides()
    for (const again of [false, true])
      for (let ticks = 0; ticks < 40; ticks++) {
        const moved = a.client.call('pptx.slides', { op: 'move', from: 0, to: 2 }).then(() => 'told', () => 'told')
        for (let i = 0; i < ticks; i++) await Promise.resolve()
        a.collab.close()
        if (again) a.collab = a.start()
        expect(await inTime(`the move, closed after ${ticks}`, moved)).toBe('told')
        if (!again) a.collab = a.start()
        expect(await inTime('joining', outcome(a))).toBe('live')
      }
  })

  test('left in the middle of an edit, started and left again, and changed before the first is through: refused', async () => {
    for (const kind of ['slides', 'text'] as const) {
      const { a } = kind === 'slides' ? await slides() : await pair()
      const direct = a.client.direct.bind(a.client) as (m: string, ...x: unknown[]) => Promise<unknown>
      a.client.direct = (async (m: string, ...x: unknown[]) => {
        if (m === 'collab.pptx.apply' || m === 'docx.page') await sleep(20)
        return direct(m, ...x)
      }) as never
      const change = (n: number) => (kind === 'slides' ? a.client.call('pptx.slides', { op: 'hide', index: n, hidden: true }) : a.client.call('docx.page', { ml: 40 + n })).catch(() => {})
      void change(0)
      await sleep(5)
      a.collab.close()
      await sleep(1)
      a.collab = a.start()
      if (kind === 'text') opInsert(a.ed, at(0), 'Q')
      a.collab.close()
      if (kind === 'slides') void change(1)
      a.collab = a.start()
      expect([kind, await inTime('joining', outcome(a))]).toEqual([kind, expect.stringMatching(REFUSED)])
    }
  })

  test('a document: closed while text is being composed: calls are answered, and it goes on once that is over', async () => {
    const { a, b } = await pair()
    const input = a.ed.input as unknown as { composing: Sel | null }
    input.composing = at(0)
    opInsert(b.ed, at(5), 'Z')
    await sleep(20)
    a.collab.close()
    await inTime('the page', a.client.call('docx.page', { ml: 40 }))
    await inTime('a save', a.client.call('save'))
    a.collab = a.start()
    await sleep(80)
    expect(a.collab.status).toBe('connecting')
    input.composing = null
    expect(await inTime('joining', outcome(a))).toMatch(REFUSED)
  })
})

/**
 * B adds a comment and types Z at the start while away, and comes back; A is in the middle of applying that (`how`: the
 * engine takes its time to say what the comment was, or text is being composed) when `then` is done. Goes on once A may.
 */
async function applying(how: 'comment' | 'composing', then: (a: Person, b: Person) => unknown) {
  const { a, b } = await pair()
  const direct = a.client.direct.bind(a.client) as (m: string, ...x: unknown[]) => Promise<unknown>
  const input = a.ed.input as unknown as { composing: Sel | null }
  let go = () => {}
  const wait = new Promise<void>((r) => (go = r))
  let begun = () => {}
  const busy = new Promise<void>((r) => (begun = r))
  if (how === 'comment')
    a.client.direct = (async (m: string, ...x: unknown[]) => {
      if (m === 'comments.list') (begun(), await wait)
      return direct(m, ...x)
    }) as never
  else input.composing = at(0)
  const wire = (b.collab.session as unknown as { transport: MemoryTransport }).transport
  wire.drop()
  void b.client.call('comments.set', '000000B1', { id: '000000B1', author: { name: 'Bob' }, time: '2026-12-01T10:00:00Z', text: 'n' })
  await b.collab.session.idle()
  opInsert(b.ed, at(0), 'Z')
  wire.connect()
  await (how === 'comment' ? busy : sleep(30))
  await then(a, b)
  go()
  input.composing = null
  return { a, b }
}

describe('closed and started again while a batch of somebody else is being applied (#513)', () => {
  const again = (a: Person, user = 'Ann') => {
    a.collab.close()
    a.collab = a.start('r', user)
  }
  const same = async (a: Person, b: Person, is: string) => {
    await settle(a, b)
    expect([text(a), text(b)]).toEqual([is, is])
    expect(await digest(a)).toBe(await digest(b))
    // (nothing of it came back as an edit of A's)
    await sleep(30)
    expect([text(a), text(b)]).toEqual([is, is])
  }
  for (const how of ['comment', 'composing'] as const) {
    for (const user of ['Ann', 'Anna'])
      for (const times of [1, 2, 3])
        test(`${how}, ${times} times, as ${user}: it is in the room once`, async () => {
          const { a, b } = await applying(how, async (a) => {
            for (let i = 0; i < times; i++) {
              again(a, user)
              if (i % 2) await sleep(2)
            }
          })
          await same(a, b, 'ZaXbcY')
        })
    test(`${how}: what is typed meanwhile is sent once, and goes where it was typed`, async () => {
      const { a, b } = await applying(how, (a) => {
        again(a)
        opInsert(a.ed, at(5), 'q')
        opInsert(a.ed, at(3), 'r')
      })
      await same(a, b, 'ZaXbrcYq')
    })
    test(`${how}: the same without leaving`, async () => {
      const { a, b } = await applying(how, (a) => {
        opInsert(a.ed, at(5), 'q')
        opInsert(a.ed, at(3), 'r')
      })
      await same(a, b, 'ZaXbrcYq')
    })
    test(`${how}: typed before it is closed, and after`, async () => {
      const { a, b } = await applying(how, (a) => {
        opInsert(a.ed, at(5), 'p')
        again(a)
        opInsert(a.ed, at(6), 'q')
      })
      await same(a, b, 'ZaXbcYpq')
    })
  }
})

describe('closed and started again with something not sent yet that the engine has a part in (#513)', () => {
  const wire = (p: Person) => (p.collab.session as unknown as { transport: MemoryTransport }).transport
  const again = (p: Person) => {
    p.collab.close()
    p.begin()
  }
  test('typed in a session that was closed before it began: refused, not left out', async () => {
    const { a, b } = await pair()
    const direct = a.client.direct.bind(a.client) as (m: string, ...x: unknown[]) => Promise<unknown>
    let go = () => {}
    const wait = new Promise<void>((r) => (go = r))
    a.client.direct = (async (m: string, ...x: unknown[]) => (m === 'comments.set' && (await wait), direct(m, ...x))) as never
    void a.client.call('comments.set', '000000A1', { id: '000000A1', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'n' })
    await sleep(5)
    again(a)
    again(a)
    opInsert(a.ed, at(0), 'Q')
    again(a)
    go()
    if (/live/.test((await outcome(a))!)) {
      await settle(a, b)
      expect(text(b)).toBe(text(a))
    } else expect(a.collab.session.error).toMatch(REFUSED)
  })

  test('a comment resolved offline is there, and resolved, for both', async () => {
    const { a, b } = await pair()
    await b.client.call('comments.set', '000000B1', { id: '000000B1', author: { name: 'Bob' }, time: '2026-12-01T10:00:00Z', text: 'look here' })
    await settle(a, b)
    const notes = (p: Person) => p.client.direct('comments.list').then((l) => l.map((c) => `${c.id} ${c.text} ${!!c.done}`))
    expect(await notes(a)).toEqual(['000000B1 look here false'])
    wire(a).drop()
    const [c] = await a.client.call('comments.list')
    void a.client.call('comments.set', c.id, { ...c, done: true })
    await a.collab.session.idle()
    opInsert(a.ed, at(5), 'q')
    for (const x of 'rs') {
      opInsert(b.ed, at(0), x)
      await settle(b)
    }
    again(a)
    await settle(a, b)
    expect([await notes(a), await notes(b)]).toEqual([['000000B1 look here true'], ['000000B1 look here true']])
    expect([text(a), await digest(a)]).toEqual([text(b), await digest(b)])
  })

  const by = (id: number) => `w:id="${id}" w:author="Cat" w:date="2024-01-01T00:00:00Z"`
  const changed = `<w:p><w:r><w:t>one </w:t></w:r><w:ins ${by(1)}><w:r><w:t>new</w:t></w:r></w:ins><w:del ${by(2)}><w:r><w:delText>old</w:delText></w:r></w:del></w:p>`
  const inner = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${changed}</w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>`
  // (`FROM=1000 SEEDS=500 bun test test/collab-join-again.test.ts -t decide` for more)
  test('random: two people decide all, take it back and do it again, away, back and with new sessions', async () => {
    const src = await bareDocx(changed + inner + para('end'))
    const [from, seeds] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 40)]
    const bad: string[] = []
    for (let seed = from; seed < from + seeds; seed++) {
      let x = Math.imul(seed, 0x9e3779b1) | 1
      const r = (n: number) => ((x ^= x << 13), (x ^= x >>> 17), (x ^= x << 5), (x >>> 0) % n)
      const hub = new CollabHub()
      const ps = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
      await settle(...ps)
      const did: string[] = []
      for (let i = 0; i < 12; i++) {
        const who = r(2)
        const p = ps[who]
        const act = ['accept', 'reject', 'undo', 'undo', 'redo', 'type', 'away', 'away', 'back', 'again', 'wait'][r(11)]
        did.push(`${'AB'[who]} ${act}`)
        if (act === 'accept' || act === 'reject') void p.ed.reviewAll(act === 'accept').catch(() => did.push('(refused)')) // (while a session begins)
        else if (act === 'undo') p.ed.undo()
        else if (act === 'redo') p.ed.redo()
        else if (act === 'type') opInsert(p.ed, at(0), 'xyz'[r(3)])
        else if (act === 'away') wire(p).drop()
        else if (act === 'back') wire(p).connect()
        else if (act === 'again') again(p)
        else await sleep(r(12))
        if (r(3)) await sleep(3)
      }
      for (const p of ps) if (p.collab.status !== 'live') wire(p).connect()
      try {
        await settle(...ps)
        await sleep(10)
        await settle(...ps)
        const [a, b] = await Promise.all(ps.map(async (p) => `${text(p)} ${await digest(p)}`))
        if (a !== b) bad.push(`${seed}: ${did.join(', ')}`)
      } catch (e) {
        // (refused, and said so: what is not in the shared copy is still in this one)
        if (!ps.some((p) => p.collab.status === 'error' && /save this copy first to keep/.test(p.collab.session.error ?? ''))) bad.push(`${seed}: ${did.join(', ')}: ${(e as Error).message}`)
      }
      for (const p of ps) p.collab.close(), p.client.destroy()
      open.length = 0
    }
    expect(bad).toEqual([])
  }, 300_000)
  for (const left of [false, true])
    test(`accepted offline, which came too late, and undone offline${left ? ', with a new session' : ''}: the other can decide again`, async () => {
      const hub = new CollabHub()
      const src = await bareDocx(changed + inner + para('end'))
      const [a, b] = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
      await settle(a, b)
      wire(a).drop()
      const a1 = a.ed.reviewAll(true)
      while (!a.collab.pending) await sleep(2)
      await b.ed.reviewAll(false)
      await settle(b)
      wire(a).connect()
      await a1
      await settle(a, b)
      expect([text(a), await digest(a)]).toEqual([text(b), await digest(b)])
      wire(a).drop()
      a.ed.undo()
      await sleep(10)
      b.ed.undo()
      await settle(b)
      await b.ed.reviewAll(true)
      await settle(b)
      if (left) again(a)
      else wire(a).connect()
      await settle(a, b)
      await sleep(20)
      await settle(a, b)
      expect([text(a), await digest(a)]).toEqual([text(b), await digest(b)])
    })
  for (const [mine, theirs] of [[true, false], [false, true], [true, true]])
    for (const back of [false, true])
      test(`all ${mine ? 'accepted' : 'rejected'} offline${back ? ', and taken back' : ''}, while the other ${theirs ? 'accepts' : 'rejects'} all: both have the same`, async () => {
        const hub = new CollabHub()
        const src = await bareDocx(changed + inner + para('end'))
        const [a, b] = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
        await settle(a, b)
        wire(a).drop()
        const a1 = a.ed.reviewAll(mine)
        while (!a.collab.pending) await sleep(2)
        if (back) a.ed.undo()
        await sleep(10)
        await b.ed.reviewAll(theirs)
        await settle(b)
        opInsert(b.ed, at(0), 'z')
        await settle(b)
        again(a)
        await a1.catch(() => {})
        await settle(a, b)
        await sleep(20)
        await settle(a, b)
        expect([text(a), await digest(a)]).toEqual([text(b), await digest(b)])
      })
})

type Do = (c: DocumentClient) => Promise<unknown>
const set = (input: string, r = 3): Do => (c) => c.call('xlsx.set', 0, [{ r, c: 3, input }])
const box = (x = 10): Do => (c) => c.call('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x, y: 10, w: 50, h: 50 } }])
const note = (text: string): Do => (c) => c.call('comments.set', '000000A1', { id: '000000A1', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text, at: { sheet: 'xl/worksheets/sheet1.xml', r: 1, c: 1 } })
/** the text of the comment the file has */
const says = (text: string): Do => async (c) => { const [first] = await c.call('comments.list'); await c.call('comments.set', first.id, { ...first, text }) }
const all = (...x: Do[]): Do => async (c) => { for (const f of x) await f(c) }

/** what is done in the room before, what changes nothing, and what does */
const KINDS: Record<string, { first: Do; same: Record<string, Do>; other: Record<string, Do> }> = {
  'comments.docx': {
    first: says('a'),
    same: {
      'the page set as it is': async (c) => c.call('docx.page', { ml: (await c.call('docx.page', {})).page.ml }),
      'a comment as it is': says('a'),
      'a comment, and back': all(says('b'), says('a')),
    },
    other: {
      'the page': (c) => c.call('docx.page', { ml: 40 }),
      'the page, past the session': (c) => c.direct('docx.page', { ml: 40 }),
      'a comment': says('b'),
      // (nothing shows it, but it is in the file, and in no other copy of the room)
      'a picture put in the file': (c) => c.call('docx.image', new Uint8Array([137, 80, 78, 71]).buffer, 'png'),
    },
  },
  'sample.xlsx': {
    first: set('mine'),
    same: {
      'undo with nothing to undo': (c) => c.call('xlsx.undo'),
      'redo with nothing to redo': (c) => c.call('xlsx.redo'),
      'replace that finds nothing': (c) => c.call('xlsx.replace', 0, 'nowhere to be found', 'x'),
      'a call that is refused': (c) => c.call('xlsx.set', 99, [{ r: 0, c: 0, input: 'x' }]).then(() => Promise.reject(new Error('not refused')), () => {}),
      'the same value': set('mine'),
      'a value, and back': all(set('b'), set('mine')),
      'a value, and undo': all(set('b'), (c) => c.call('xlsx.undo')),
    },
    other: {
      'a value': set('b'),
      'a value, past the session': (c) => c.direct('xlsx.set', 0, [{ r: 3, c: 3, input: 'b' }]),
      'a format': (c) => c.call('xlsx.format', 0, { r0: 3, c0: 3, r1: 3, c1: 3 }, { b: true }),
      'a width': (c) => c.call('xlsx.sheetOp', 0, { op: 'colWidth', c0: 1, c1: 1, px: 222 }),
      'a sheet': (c) => c.call('xlsx.bookOp', { op: 'add' }),
      'a comment': note('b'),
    },
  },
  'sample.pptx': {
    first: box(),
    same: {
      'a text opened and left': (c) => c.call('pptx.stamp'),
      'looking whether there is something to save': (c) => c.call('pptx.history'),
      'undo with nothing to undo': (c) => c.call('pptx.undo'),
      'what was typed forgotten, nothing typed': (c) => c.call('pptx.forget'),
      'a shape, and undo': all(box(90), (c) => c.call('pptx.undo')),
    },
    other: {
      'a shape': box(90),
      'a shape, past the session': (c) => c.direct('pptx.shapes', 0, [{ op: 'insert', kind: 'rect', box: { x: 90, y: 10, w: 50, h: 50 } }]),
      'a slide': (c) => c.call('pptx.slides', { op: 'duplicate', index: 0 }),
      'a slide hidden': (c) => c.call('pptx.slides', { op: 'hide', index: 0, hidden: true }),
      'a comment on a shape': (c) => {
        const at = { slide: c.info.pptx!.slides[0].path, x: 0, y: 0, on: { shape: 2, x: 5, y: 5 } }
        return c.call('comments.set', '{0C0C0C0C-0000-4000-8000-000000000001}', { id: '{0C0C0C0C-0000-4000-8000-000000000001}', author: { name: 'Ann' }, time: '2026-01-02T03:04:05Z', text: 'b', at })
      },
    },
  },
}

/** what A is in the middle of: `b` what somebody else does, `a` what A has done before, `last` what A does right before */
const text1 = (t: string, o = 0) => (p: Person) => void opInsert(p.ed, at(o), t)
const MIDWAY: Record<string, Record<string, { a?: (p: Person) => unknown; b?: (p: Person) => unknown; last?: (p: Person) => unknown; snapshot?: true }>> = {
  'a.docx': {
    'text and a comment': { b: async (p) => (text1('Z')(p), await note('b')(p.client), text1('Y', 2)(p)) },
    'a page and text': { b: async (p) => (text1('Z')(p), await p.client.call('docx.page', { ml: 40 }), text1('Y', 2)(p)) },
    'text over a change of A`s on its way': { a: text1('Q', 1), b: async (p) => (await note('b')(p.client), text1('Z')(p)) },
    'A`s page set right before': { b: text1('Z'), last: (p) => p.client.call('docx.page', { ml: 41 }) },
    'A`s undo right before': { a: text1('Q', 1), b: text1('Z'), last: (p) => p.ed.undo() },
    'a snapshot': { snapshot: true, b: async (p) => (text1('Z')(p), await note('b')(p.client), text1('Y', 2)(p)) },
  },
  'sample.xlsx': {
    cells: { b: (p) => set('z')(p.client) },
    'a row and a comment': { b: async (p) => (await note('b')(p.client), await p.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 1 }), await set('z')(p.client)) },
    'a row over a cell of A`s on its way': { a: (p) => set('q')(p.client), b: (p) => p.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 1, n: 1 }) },
    'A`s undo right before': { a: (p) => set('q')(p.client), b: (p) => set('z', 5)(p.client), last: (p) => p.client.call('xlsx.undo') },
    'a snapshot': { snapshot: true, b: async (p) => (await set('z')(p.client), await note('b')(p.client)) },
  },
  'sample.pptx': {
    'a shape': { b: (p) => box(60)(p.client) },
    'a shape and a slide': { b: async (p) => (await box(60)(p.client), await p.client.call('pptx.slides', { op: 'duplicate', index: 0 }), await box(80)(p.client)) },
    'a shape over one of A`s on its way': { a: (p) => box(20)(p.client), b: (p) => box(60)(p.client) },
    'A`s undo right before': { a: (p) => box(20)(p.client), b: (p) => box(60)(p.client), last: (p) => p.client.call('pptx.undo') },
    'a snapshot': { snapshot: true, b: async (p) => (await box(60)(p.client), await p.client.call('pptx.slides', { op: 'duplicate', index: 0 })) },
  },
}

describe('left in the middle of its work, once and twice: the document is as if it had not been (#513)', () => {
  for (const [file, cases] of Object.entries(MIDWAY))
    for (const [name, k] of Object.entries(cases))
      test(`${file}: ${name}`, async () => {
        const src = file === 'a.docx' ? await bareDocx(para('abc')) : new File([await Bun.file(`${import.meta.dir}/../playground/public/samples/${file}`).arrayBuffer()], file)
        /** `after`: how many answers of the engine A waits for before it leaves; undefined: it stays */
        const run = async (after?: number, times = 1) => {
          const hub = new CollabHub()
          const b = await person(hub, src, 'Bob')
          let a = k.snapshot ? undefined : await person(hub, src, 'Ann')
          await settle(b, ...(a ? [a] : []))
          if (k.snapshot) {
            await k.b!(b)
            await settle(b)
            const server = await DocumentClient.open(src, { worker: false })
            const fresh = () => DocumentClient.open(src, { worker: false })
            const snap = await compact(server, { batches: hub.rooms.get('r')!.log, fresh })
            // (a text is brought there from the file of the room, the others are opened as they are by then)
            const now = snap.init ? src : new File([(await server.call('save')) as Blob], file)
            server.destroy()
            expect(hub.snapshot('r', snap)).toBe(true)
            a = await person(hub, now, 'Ann', { base: snap.seq, held: true })
          }
          const p = a!
          let left = after
          const leave = () => {
            for (let i = 0; i < times; i++) {
              p.collab.close()
              p.collab = p.start()
            }
          }
          const direct = p.client.direct.bind(p.client) as (m: string, ...x: unknown[]) => Promise<unknown>
          p.client.direct = (async (m: string, ...x: unknown[]) => {
            await sleep(1)
            const res = await direct(m, ...x)
            if (left !== undefined && /^(comments\.set|docx\.page|collab\.(xlsx|pptx)\.(apply|revert))$/.test(m) && left-- === 0) leave()
            return res
          }) as never
          if (k.snapshot) {
            p.begin()
            await sleep(3)
            await k.b!(b)
          }
          else {
            if (k.a) (p.collab.session as unknown as { transport: MemoryTransport }).transport.drop()
            await k.a?.(p)
            const wire = (b.collab.session as unknown as { transport: MemoryTransport }).transport
            wire.drop()
            void Promise.resolve(k.b!(b)).catch(() => {})
            await b.collab.session.idle()
            wire.connect()
            await settle(b)
            if (k.a) (p.collab.session as unknown as { transport: MemoryTransport }).transport.connect()
            void Promise.resolve(k.last?.(p)).catch(() => {})
          }
          await settle(p, b)
          await sleep(10)
          await settle(p, b)
          expect([after, times, await digest(p), text(p)]).toEqual([after, times, await digest(b), text(b)])
          // (a shape gets an id by lot: how many there are, and where)
          const slides = p.client.kind === 'pptx' && (await Promise.all(p.client.info.pptx!.slides.map((_, i) => p.client.call('pptx.slide', i)))).map((m) => m.els.map((e) => `${e.t} ${e.box.x} ${e.box.y}`))
          return { is: slides || `${await digest(p)} ${text(p)}`, left: left! < 0 }
        }
        const { is } = await run()
        let n = 0
        for (let after = 0; after < 6; after++)
          for (const times of [1, 2]) {
            const x = await run(after, times)
            if (x.left) n++
            // (its caller was told that it is not done, or it is in the room: either is the same for both)
            if (!k.last) expect([after, times, x.is]).toEqual([after, times, is])
          }
        if (file !== 'a.docx' || !/undo/.test(name)) expect(n).toBeGreaterThan(0)
      }, 60_000)
})

describe('what counts as a change made in between (#513)', () => {
  for (const [file, k] of Object.entries(KINDS)) {
    const room = async () => {
      const hub = new CollabHub()
      const src = file === 'comments.docx' ? await wordDocx() : new File([await Bun.file(`${import.meta.dir}/../playground/public/samples/${file}`).arrayBuffer()], file)
      const [a, b] = [await person(hub, src, 'Ann'), await person(hub, src, 'Bob')]
      await settle(a, b)
      await k.first(b.client)
      await settle(a, b)
      return [a, b] as const
    }
    for (const wait of [false, true]) {
      const when = wait ? 'a moment after it was closed' : 'at once after it was closed'
      test(`${file}: a save, ${Object.keys(k.same).join(', ')}: none, ${when}`, async () => {
        const [a, b] = await room()
        for (const [name, f] of [['nothing', async () => {}] as const, ['a save', (c: DocumentClient) => c.call('save')] as const, ...Object.entries(k.same)]) {
          a.collab.close()
          if (wait) await sleep(30)
          await f(a.client)
          a.collab = a.start()
          expect([name, await outcome(a)]).toEqual([name, 'live'])
        }
        await settle(a, b)
        await k.other[Object.keys(k.other)[0]](a.client)
        await settle(a, b)
        expect(await digest(a)).toBe(await digest(b))
      }, 30_000)
      test(`${file}: ${Object.keys(k.other).join(', ')}: refused, ${when}`, async () => {
        for (const [name, f] of Object.entries(k.other)) {
          const [a] = await room()
          a.collab.close()
          if (wait) await sleep(30)
          // (not waited for: the next session starts before it is answered)
          void f(a.client).catch(() => {})
          await Promise.resolve()
          a.collab = a.start()
          expect([name, await outcome(a)]).toEqual([name, expect.stringMatching(REFUSED)])
        }
      }, 30_000)
    }
  }
})
