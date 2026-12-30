/**
 * Two people join, split or delete over the same paragraphs at the same moment (#149): what neither deleted is in the
 * document once, what one of them deleted is gone, and every split and join stands; the same whoever's the hub has first.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { DocxCollab, type DocxOp } from '../src/collab/docx'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { relooked } from '../src/react/docx/merge'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { idsTwice } from './collab-fuzz-docx'
import { bareDocx, para } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}

/** `wire.ms`: how long a message takes */
async function join(hub: CollabHub, name: string, src: Blob) {
  const x = await load(src)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const wire = { ms: 1 }
  const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name } })
  return { ...x, name, wire, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** the paragraphs as text, `^` before the part after a page break */
const said = (blocks: Block[]): string[] => blocks.map((b) => (b.t === 'p' ? (b.pb ? '^' : '') + runsText(b.runs as RRun[]) : `[${b.t}]`))
const pids = (c: Copy) => c.st.blocks.map((b) => (b as Paragraph).pid)
const xmlOf = async (file: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(file))).bytes('word/document.xml'))

/** every copy, its file (saved twice alike) and one that joins later (the whole history, a snapshot) hold `want` */
async function same(cs: Copy[], want: string[], hub: CollabHub, src: Blob) {
  const files: string[] = []
  const digests: unknown[] = []
  const check = async (client: DocumentClient) => {
    const first = await client.call('save')
    const again = await load(first)
    expect(said(again.st.blocks)).toEqual(want)
    again.client.destroy()
    files.push(await xmlOf(first))
    expect(await xmlOf(await client.call('save'))).toBe(files[files.length - 1])
    digests.push(await client.call('collab.digest'))
  }
  for (const c of cs) {
    expect(said(c.st.blocks)).toEqual(want)
    expect(idsTwice(c.st.blocks)).toEqual([])
    await check(c.client)
  }
  expect(new Set(cs.map((c) => JSON.stringify(pids(c)))).size).toBe(1)
  const taken = await DocumentClient.open(src, { worker: false })
  const snap = await compact(taken, { batches: hub.rooms.get('d')!.log, fresh: () => DocumentClient.open(src, { worker: false }) })
  const late = await DocumentClient.open(src, { worker: false })
  await compact(late, { from: decode<Snapshot>(encode(snap)), batches: [] })
  for (const c of [taken, late]) {
    await check(c)
    c.destroy()
  }
  expect(new Set(files).size).toBe(1)
  expect(new Set(digests).size).toBe(1)
}

const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
const line = (t: string) => [{ t: 'text', text: t } as unknown as RRun & Inline]
const body = (...texts: string[]) => texts.map((t) => para(t)).join('')
const FOUR = body('Alpha', 'Beta', 'Gamma', 'End')
const CUT = (a: string, b: string) => `<w:p><w:r><w:t>${a}</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>${b}</w:t></w:r></w:p>`

type Step = (c: Copy) => void
const back = (p: number): Step => (c) => opBackspace(c.ed, at(p, 0))
const fwd = (p: number, o: number): Step => (c) => opDeleteForward(c.ed, at(p, o))
const enter = (p: number, o: number): Step => (c) => opEnter(c.ed, at(p, o))
const del = (a: number, o: number, b: number, p: number): Step => (c) => opDelete(c.ed, at(a, o, b, p))
const type = (p: number, o: number, t: string): Step => (c) => opInsert(c.ed, at(p, o), t)
const paste = (p: number, o: number, ...ls: string[]): Step => (c) => opInsertRuns(c.ed, at(p, o), ls.map(line))
const back1 = (p: number, o: number): Step => (c) => opBackspace(c.ed, at(p, o))
const over = (a: number, o: number, b: number, p: number, t: string): Step => (c) => opInsert(c.ed, at(a, o, b, p), t)
const lists = (c: Copy) => c.st.blocks.map((b) => (b as Paragraph).lst ?? '-').join(' ')
const list = (a: number, b = a): Step => (c) => {
  c.ed.input.sel = () => at(a, 0, b, 1)
  c.ed.setPara({ list: 'bullet' }, {}, at(a, 0, b, 1))
}
const all = (...steps: Step[]): Step => (c) => steps.forEach((s) => s(c))

/** `n` editors on `doc`: each does its steps before it hears of the others, the hub has them in the order `first` says */
async function room(doc: string, n: number, run: (cs: Copy[], hub: CollabHub, src: Blob) => Promise<void>) {
  const hub = new CollabHub()
  const src = await bareDocx(doc)
  const cs: Copy[] = []
  for (let i = 0; i < n; i++) cs.push(await join(hub, 'ABC'[i], src))
  await settle(cs)
  try {
    await run(cs, hub, src)
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}
async function race(cs: Copy[], first: number[], steps: Step[]) {
  first.forEach((who, k) => (cs[who].wire.ms = 1 + k * 12))
  cs.forEach((c, i) => steps[i](c))
  await settle(cs)
  for (const c of cs) c.wire.ms = 1
}

/** both orders at the hub give `want` */
function both(name: string, doc: string, a: Step, b: Step, want: string[]) {
  test(name, async () => {
    for (const first of [[0, 1], [1, 0]])
      await room(doc, 2, async (cs, hub, src) => {
        await race(cs, first, [a, b])
        await same(cs, want, hub, src)
      })
  })
}

describe('collab docx: the same paragraphs joined, split, deleted by two at the same moment', () => {
  // (these and the first with equal characters below are the cases of #149)
  both('two joins, one after the other', FOUR, back(1), back(2), ['AlphaBetaGamma', 'End'])
  both('two joins with Delete', FOUR, fwd(0, 5), fwd(1, 4), ['AlphaBetaGamma', 'End'])
  both('the same join twice', FOUR, back(1), back(1), ['AlphaBeta', 'Gamma', 'End'])
  both('a split of the paragraph another is joined to', FOUR, enter(0, 2), back(1), ['Al', 'phaBeta', 'Gamma', 'End'])
  both('a split of the paragraph joined', FOUR, enter(1, 2), back(1), ['AlphaBe', 'ta', 'Gamma', 'End'])
  both('two splits', FOUR, enter(1, 1), enter(1, 3), ['Alpha', 'B', 'et', 'a', 'Gamma', 'End'])
  both('two splits at one place', FOUR, enter(1, 2), enter(1, 2), ['Alpha', 'Be', '', 'ta', 'Gamma', 'End'])
  both('two deletions over paragraphs that overlap', FOUR, del(0, 1, 1, 3), del(1, 1, 2, 2), ['Amma', 'End'])
  both('a deletion inside another', FOUR, del(0, 2, 3, 1), del(1, 1, 2, 2), ['Alnd'])
  both('a split inside a deletion', FOUR, enter(1, 2), del(0, 1, 2, 1), ['A', 'amma', 'End'])
  both('lines pasted inside a deletion', FOUR, paste(1, 2, 'one', 'two'), del(0, 1, 2, 1), ['Aone', 'twoamma', 'End'])
  both('lines pasted in the paragraph joined', FOUR, paste(1, 2, 'one', 'two'), back(1), ['AlphaBeone', 'twota', 'Gamma', 'End'])
  both('lines pasted at two places of a paragraph', FOUR, paste(1, 1, 'a', 'b'), paste(1, 3, 'c', 'd'), ['Alpha', 'Ba', 'betc', 'da', 'Gamma', 'End'])
  both('several changes on each side, sent one by one', FOUR,
    all(enter(1, 2), type(2, 0, 'X'), back(1)),
    all(back(2), enter(1, 6), type(2, 0, 'Y')),
    ['AlphaBe', 'XtaGa', 'Ymma', 'End'])
  both('a line typed after an Enter in the paragraph another joins', FOUR, all(enter(1, 4), type(2, 0, 'new line')), back(1), ['AlphaBeta', 'new line', 'Gamma', 'End'])

  // equal characters on both sides: the texts do not say which went
  const TA = body('ta', 'tax', 'End')
  both('a deletion between equal characters, and one of the first of them', TA, del(0, 0, 1, 0), del(0, 0, 0, 2), ['tax', 'End'])
  both('… and a word typed in what stays', TA, del(0, 0, 1, 0), type(1, 1, 'Z'), ['tZax', 'End'])
  both('… and a word typed in what goes', TA, del(0, 2, 1, 2), type(1, 1, 'Z'), ['taZx', 'End'])
  both('an Enter before an empty paragraph another joins', body('One', '', 'Two'), enter(0, 3), back(2), ['One', '', 'Two'])

  both('text deleted over the place of a split', FOUR, enter(2, 2), del(2, 1, 2, 4), ['Alpha', 'Beta', 'G', 'a', 'End'])

  test('which paragraph keeps its id: the one its start is in', async () => {
    for (const first of [[0, 1], [1, 0]]) {
      await room(FOUR, 2, async (cs) => {
        const [alpha, , , end] = pids(cs[0])
        await race(cs, first, [back(1), back(2)])
        expect(pids(cs[0])).toEqual([alpha, end])
      })
      await room(FOUR, 2, async (cs) => {
        const [alpha, beta, gamma, end] = pids(cs[0])
        let made: (number | undefined)[] = []
        await race(cs, first, [all(enter(1, 1), (c) => (made = [pids(c)[2]])), all(enter(1, 3), (c) => made.push(pids(c)[2]))])
        expect(pids(cs[0])).toEqual([alpha, beta, ...made, gamma, end])
      })
    }
  })
})

describe('collab docx: a change and one of the look at the same moment', () => {
  test('a paragraph made a list item while the other splits it, or joins the next one to it: both stand', async () => {
    for (const first of [[0, 1], [1, 0]])
      for (const [step, want, items] of [[enter(1, 2), ['Alpha', 'Be', 'ta', 'Gamma', 'End'], [1, 2]], [back(2), ['Alpha', 'BetaGamma', 'End'], [1]]] as const)
        await room(FOUR, 2, async (cs, hub, src) => {
          await race(cs, first, [list(1), step])
          await same(cs, [...want], hub, src)
          for (const c of cs) expect(c.st.blocks.flatMap((b, i) => ((b as Paragraph).lst ? [i] : []))).toEqual([...items])
        })
  })

  test('a paragraph made a list item, and Enter at its end: both are items', async () => {
    for (const first of [[0, 1], [1, 0]])
      for (const [step, want] of [[enter(0, 5), ['Alpha', '']], [all(enter(0, 5), type(1, 0, 'X')), ['Alpha', 'X']], [enter(0, 0), ['', 'Alpha']]] as const)
        await room(FOUR, 2, async (cs, hub, src) => {
          await race(cs, first, [list(0), step])
          await same(cs, [...want, 'Beta', 'Gamma', 'End'], hub, src)
          for (const c of cs) expect(lists(c)).toBe('bullet bullet - - -')
        })
  })

  test('a bold item centred by one while Enter at its end, or all of it deleted, gives its mark a look (#343): both stand', async () => {
    const doc = `<w:p><w:r><w:rPr><w:b/><w:sz w:val="40"/></w:rPr><w:t>Alpha</w:t></w:r></w:p>` + para('End')
    const centre: Step = (c) => c.ed.setPara({ align: 'center' }, { align: 'center' }, at(0, 0, 0, 1))
    for (const first of [[0, 1], [1, 0]])
      for (const [step, want] of [[enter(0, 5), ['Alpha', '', 'End']], [all(enter(0, 5), type(1, 0, 'X')), ['Alpha', 'X', 'End']], [del(0, 0, 0, 5), ['', 'End']], [enter(0, 0), ['', 'Alpha', 'End']]] as const)
        for (const other of [centre, type(0, 2, 'Y')])
          await room(doc, 2, async (cs, hub, src) => {
            await race(cs, [0], [list(0), () => {}])
            await race(cs, first, [other, step])
            const typed = other !== centre
            await same(cs, want.map((t, i) => (!typed ? t : want.length === 2 && !i ? 'Y' : t.replace('Al', 'AlY'))), hub, src)
            for (const c of cs) {
              const p = c.st.blocks[0] as Paragraph
              if (!typed) expect([p.ps.align, p.pd?.align]).toEqual(['center', 'center'])
              for (const [i, t] of want.entries()) if (t !== 'End' && !(typed && want.length === 2)) opInsert(c.ed, at(i, 0), 'n')
              for (const [i, t] of want.entries()) if (t !== 'End' && !(typed && want.length === 2)) expect((c.st.blocks[i] as Paragraph).runs[0]).toMatchObject({ s: { b: true, sz: 20 } })
            }
          })
  })

  test('plain text beside a mark the file gives a look: the mark stays, what anyone types in the empty line is plain (#343)', async () => {
    const doc = `<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:t>Alpha</w:t></w:r></w:p>` + para('End')
    for (const by of [0, 1])
      await room(doc, 2, async (cs, hub, src) => {
        await race(cs, [0, 1], [enter(0, 5), () => {}])
        await same(cs, ['Alpha', '', 'End'], hub, src)
        await race(cs, [0, 1], [0, 1].map((i) => (i === by ? type(1, 0, 'X') : () => {})))
        await same(cs, ['Alpha', 'X', 'End'], hub, src)
        for (const c of cs) {
          expect((c.st.blocks[1] as Paragraph).runs).toMatchObject([{ text: 'X' }])
          expect((c.st.blocks[1] as Paragraph).runs[0]).not.toMatchObject({ s: { b: true } })
          const re = await load(await c.client.call('save'))
          expect(re.st.blocks.slice(0, 2).map((b) => (b as Paragraph).runs.map((r) => (r.t === 'text' ? [r.text, !!r.s.b] : [])))).toEqual([[['Alpha', false]], [['X', false]]])
          re.client.destroy()
          expect((await xmlOf(await c.client.call('save'))).match(/<w:pPr><w:rPr><w:b\/><\/w:rPr><\/w:pPr>/g)?.length).toBe(2)
        }
      })
  })

  test('text typed over is there still when the other typed over, deleted or joined the text next to it', async () => {
    const over = (a: number, b: number, t: string): Step => (c) => opInsert(c.ed, at(0, a, 0, b), t)
    const cases: [src: string, a: Step[], b: Step[], typed: string[]][] = [
      [para('abc'), [over(1, 3, 'Z')], [del(0, 1, 0, 2), over(0, 2, 'Y')], ['YZ']],
      [para('abc'), [over(1, 3, 'Z')], [del(0, 1, 0, 2)], ['aZ']],
      [para('abc'), [over(1, 3, 'Z')], [over(0, 2, 'Y')], ['YZ']],
      [para('ab') + para('c'), [type(0, 1, 'X')], [over(0, 2, '😀'), del(0, 2, 1, 0)], ['😀Xc']],
    ]
    for (const [doc, a, b, typed] of cases)
      for (const first of [[0, 1], [1, 0]])
        await room(doc, 2, async (copies, hub, src) => {
          await race(copies, first, [all(...a), all(...b)])
          await same(copies, typed, hub, src)
        })
  })

  test('made bold by one while the other types over or deletes some of it: no text comes back or is there twice', async () => {
    const over = (a: number, b: number): Step => (c) => opInsert(c.ed, at(0, a, 0, b), 'p')
    const bold = (a: number, b: number): Step => (c) => ((c.ed.input.lastSel = at(0, a, 0, b)), c.ed.toggle('b'))
    for (const [a, b, typed] of [
      [over(1, 3), [0, 2], 'apd'],
      [over(1, 3), [2, 4], 'apd'],
      [over(1, 3), [1, 3], 'apd'],
      [over(1, 3), [0, 4], 'apd'],
      [over(0, 4), [1, 2], 'p'],
      [del(0, 1, 0, 3), [0, 4], 'ad'],
      [del(0, 1, 0, 2), [0, 3], 'acd'],
      [type(0, 1, 'p'), [0, 3], 'apbcd'],
    ] as [Step, [number, number], string][])
      for (const first of [[0, 1], [1, 0]])
        await room(para('abcd'), 2, async (copies, hub, src) => {
          await race(copies, first, [a, bold(...b)])
          await same(copies, [typed], hub, src)
          copies[0].ed.undo()
          await settle(copies)
          await same(copies, ['abcd'], hub, src)
        })
  })
})

describe('collab docx: a paragraph a page break cuts, changed by two', () => {
  const DOC = para('Alpha') + CUT('Pre', 'Post') + para('Gamma') + para('End')
  both('joined at both ends', DOC, back(1), back(3), ['AlphaPre', '^PostGamma', 'End'])
  both('split before the break, joined after it', DOC, enter(1, 1), back(3), ['Alpha', 'P', 're', '^PostGamma', 'End'])
  both('the break taken out, and a split after it', DOC, back(2), enter(2, 2), ['Alpha', 'PrePo', 'st', 'Gamma', 'End'])
  both('the part after the break deleted, and a split at its end', DOC, del(1, 3, 2, 4), enter(2, 4), ['Alpha', 'Pre', '', 'Gamma', 'End'])
  both('typed in the paragraph another joins to its last part', DOC, type(3, 1, 'XYZ'), back(3), ['Alpha', 'Pre', '^PostGXYZamma', 'End'])
})

describe('collab docx: three at once', () => {
  test('joins, splits and typing, in every order at the hub', async () => {
    for (const first of [[0, 1, 2], [0, 2, 1], [1, 0, 2], [1, 2, 0], [2, 0, 1], [2, 1, 0]]) {
      await room(FOUR, 3, async (cs, hub, src) => {
        await race(cs, first, [back(1), back(2), back(3)])
        await same(cs, ['AlphaBetaGammaEnd'], hub, src)
      })
      await room(FOUR, 3, async (cs, hub, src) => {
        await race(cs, first, [all(enter(0, 2), type(1, 0, 'X')), all(back(1), type(0, 9, 'Y')), all(enter(1, 2), back(3))])
        await same(cs, ['Al', 'XphaBe', 'taYGamma', 'End'], hub, src)
      })
    }
  }, 30_000)
})

describe('collab docx: two or three changes at one place', () => {
  const orders = [[0, 1], [1, 0]]
  const every = [[0, 1, 2], [0, 2, 1], [1, 0, 2], [1, 2, 0], [2, 0, 1], [2, 1, 0]]
  const bold = (p: number, a: number, b: number, q = p): Step => (c) => ((c.ed.input.lastSel = at(p, a, q, b)), c.ed.toggle('b'))
  const undo: Step = (c) => c.ed.undo()
  /** the bold text of each paragraph */
  const boldOf = (c: Copy) => c.st.blocks.map((b) => (b.t === 'p' ? (b.runs as RRun[]).map((r) => (r.t === 'text' && (r.s as { b?: boolean } | undefined)?.b ? r.text : '')).join('') : ''))
  const TABLE = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>T</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'

  test('bold over a paragraph the other pasted lines in, one of them deleted then with a table', async () => {
    const cut: Step = (c) => c.ed.deleteAcross({ pa: '0', o: 1 }, { pa: '2', o: 1 })
    for (const first of orders)
      await room(para('Alpha') + TABLE + body('Beta', 'Gamma'), 2, async (cs, hub, src) => {
        await race(cs, first, [all(paste(2, 1, 'X', 'Y'), cut), bold(2, 0, 4)])
        await same(cs, ['AX', 'Yeta', 'Gamma'], hub, src)
        if (first[0]) return
        undo(cs[0])
        await settle(cs)
        await same(cs, ['Alpha', '[tbl]', 'BX', 'Yeta', 'Gamma'], hub, src)
      })
  })

  both('bold over two paragraphs, one of them deleted with a table', para('Alpha') + TABLE + body('Beta', 'Gamma'), (c) => c.ed.deleteAcross({ pa: '0', o: 1 }, { pa: '2', o: 1 }), bold(2, 0, 5, 3), ['Aeta', 'Gamma'])

  test('a deletion around what one typed, some of it deleted with a table by the third: all of it goes', async () => {
    for (const first of every)
      for (const [mine, want] of [[del(2, 0, 2, 7), ['AX']], [del(2, 0, 2, 6), ['AXg']]] as const)
        await room(para('Alpha') + TABLE + body('abcdefg', 'End'), 3, async (cs, hub, src) => {
          await race(cs, first, [type(2, 3, 'X'), (c) => c.ed.deleteAcross({ pa: '0', o: 1 }, { pa: '2', o: 1 }), mine])
          await same(cs, [...want, 'End'], hub, src)
        })
  })

  test('text coloured by two, by one over two paragraphs: the last one stays, and the list of the other', async () => {
    const red = (a: number, x: number, b: number, y: number, c: string): Step => (e) => {
      e.ed.input.sel = () => at(a, x, b, y)
      e.ed.format({ color: c }, { color: c })
    }
    for (const first of orders)
      await room(body('abc', 'de'), 2, async (cs, hub, src) => {
        await race(cs, first, [red(0, 1, 1, 1, '#ff0000'), all(red(0, 1, 0, 3, '#0000ff'), list(0))])
        await same(cs, ['abc', 'de'], hub, src)
        for (const c of cs) {
          expect(lists(c)).toBe('bullet -')
          const colors = c.st.blocks.map((b) => (b as Paragraph).runs.map((r) => [(r as { text: string }).text, (r as { s?: { color?: string } }).s?.color?.toLowerCase()]))
          expect(colors[0][1]).toEqual(['bc', first[0] ? '#ff0000' : '#0000ff'])
          expect(colors[1][0]).toEqual(['d', '#ff0000'])
        }
      })
  })

  test('deleted by one who was offline what the other had deleted by then: the undo brings back the rest', async () => {
    await room(FOUR, 2, async (cs, hub, src) => {
      const { transport } = cs[1].collab.session as unknown as { transport: MemoryTransport }
      transport.drop()
      await sleep(5)
      del(1, 1, 1, 2)(cs[1])
      del(0, 1, 1, 3)(cs[0])
      await sleep(30)
      transport.connect()
      await settle(cs)
      await same(cs, ['Aa', 'Gamma', 'End'], hub, src)
      undo(cs[0])
      await settle(cs)
      await same(cs, ['Alpha', 'Bta', 'Gamma', 'End'], hub, src)
    })
  })

  // equal characters next to the change: which of them it is of is known however it was made
  for (const [name, doc, a, b, want] of [
    ['Backspace, and the same one selected and deleted', 'aab', back1(0, 1), del(0, 0, 0, 1), 'ab'],
    ['Backspace, and the other one selected and deleted', 'aab', back1(0, 1), del(0, 1, 0, 2), 'b'],
    ['Delete', 'aab', fwd(0, 0), del(0, 0, 0, 1), 'ab'],
    ['the word before the caret', 'aa aa b', (c) => opBackspace(c.ed, at(0, 3), true), del(0, 0, 0, 3), 'aa b'],
    ['the word after it', 'aa aa b', (c) => opDeleteForward(c.ed, at(0, 0), true), del(0, 0, 0, 2), ' aa b'],
    ['one typed over two', 'aab', over(0, 0, 0, 2, 'a'), del(0, 0, 0, 1), 'ab'],
    ['one typed over two, and the second deleted', 'aab', over(0, 0, 0, 2, 'a'), del(0, 1, 0, 2), 'ab'],
    ['all typed over', 'ab', over(0, 0, 0, 2, 'xb'), del(0, 1, 0, 2), 'xb'],
  ] as [string, string, Step, Step, string][])
    both(`equal characters: ${name}`, para(doc), a, b, [want])

  const DELETED = '<w:p><w:del w:id="1" w:author="X"><w:r><w:delText>a</w:delText></w:r></w:del><w:r><w:t>ab</w:t></w:r></w:p>'
  both('equal characters: deletions accepted', DELETED + DELETED, (c) => c.ed.review(true, true), all(del(0, 0, 0, 1), del(1, 1, 1, 2)), ['ab', 'b'])
  both('equal characters: two paragraphs typed over', body('a', 'b'), over(0, 0, 1, 1, 'xb'), del(1, 0, 1, 1), ['xb'])

  both('an emoji deleted while all is typed over by one that shares a half with it', body('a', '😀'), over(0, 0, 1, 2, '🈀'), del(1, 0, 1, 2), ['🈀'])

  test('a join, Enter and lines pasted at the place of it: the same in every order', async () => {
    const seen = new Set<string>()
    for (const first of every)
      await room(body('abc', 'de'), 3, async (cs, hub, src) => {
        await race(cs, first, [back(1), enter(1, 0), paste(0, 3, 'X', 'Y')])
        const now = said(cs[0].st.blocks)
        await same(cs, now, hub, src)
        seen.add(now.join('|'))
      })
    expect([...seen]).toEqual(['abcX|Y|de'])
  })

  test('bold and a list at the same moment: both stay', async () => {
    for (const first of orders)
      await room(para('abc') + para('End'), 2, async (cs, hub, src) => {
        await race(cs, first, [bold(0, 0, 2), list(0)])
        await same(cs, ['abc', 'End'], hub, src)
        for (const c of cs) expect([boldOf(c), lists(c)]).toEqual([['ab', ''], 'bullet -'])
      })
  })

  test('a change that changes nothing takes nothing of what the other did', async () => {
    for (const first of orders) {
      await room(FOUR, 2, async (cs, hub, src) => {
        // (from the end of a paragraph to the start of the next one)
        await race(cs, first, [bold(0, 5, 0, 1), bold(1, 0, 4)])
        await same(cs, ['Alpha', 'Beta', 'Gamma', 'End'], hub, src)
        for (const c of cs) expect(boldOf(c)).toEqual(['', 'Beta', '', ''])
      })
      await room(FOUR, 2, async (cs, hub, src) => {
        list(0, 1)(cs[0])
        await settle(cs)
        await race(cs, first, [list(0, 1), bold(1, 0, 4)])
        await same(cs, ['Alpha', 'Beta', 'Gamma', 'End'], hub, src)
        for (const c of cs) expect([boldOf(c), lists(c)]).toEqual([['', 'Beta', '', ''], 'bullet bullet - -'])
      })
      await room(body('ab', '', 'cd'), 3, async (cs, hub, src) => {
        await race(cs, first[0] ? [1, 2, 0] : [2, 1, 0], [all(bold(0, 2, 0, 1), del(1, 0, 2, 0)), type(0, 0, 'X'), bold(2, 0, 2)])
        await same(cs, ['Xab', 'cd'], hub, src)
      })
      // the paragraph the one makes a list item is joined to another by then, which the other makes one
      await room(body('abc', 'de', 'f'), 2, async (cs, hub, src) => {
        await race(cs, first, [list(2), all(back(2), list(0, 1))])
        await same(cs, ['abc', 'def'], hub, src)
        for (const c of cs) expect(lists(c)).toBe('bullet bullet')
      })
    }
  })

  test('bold over two paragraphs and a list of the first and Enter in it: all stay', async () => {
    for (const first of orders)
      await room(FOUR, 2, async (cs, hub, src) => {
        await race(cs, first, [bold(0, 1, 2, 1), all(list(0), enter(0, 3))])
        await same(cs, ['Alp', 'ha', 'Beta', 'Gamma', 'End'], hub, src)
        for (const c of cs) expect([boldOf(c), lists(c)]).toEqual([['lp', 'ha', 'Be', '', ''], 'bullet bullet - - -'])
      })
  })
})

describe('collab docx: undo and redo of a join, a split or lines pasted', () => {
  const orders = [[0, 1], [1, 0]]
  const undo: Step = (c) => c.ed.undo()
  const redo: Step = (c) => c.ed.redo()

  // [what each did; the document with both, with what b did alone, with what a did alone]
  const crossed: [name: string, doc: string, a: Step, b: Step, both: string[], his: string[], hers: string[]][] = [
    ['two joins', FOUR, back(1), back(2), ['AlphaBetaGamma'], ['Alpha', 'BetaGamma'], ['AlphaBeta', 'Gamma']],
    ['the same join twice', FOUR, back(1), back(1), ['AlphaBeta', 'Gamma'], ['AlphaBeta', 'Gamma'], ['AlphaBeta', 'Gamma']],
    ['a split and a join', FOUR, enter(0, 2), back(1), ['Al', 'phaBeta', 'Gamma'], ['AlphaBeta', 'Gamma'], ['Al', 'pha', 'Beta', 'Gamma']],
    ['a split of the paragraph joined', FOUR, enter(1, 2), back(1), ['AlphaBe', 'ta', 'Gamma'], ['AlphaBeta', 'Gamma'], ['Alpha', 'Be', 'ta', 'Gamma']],
    ['two splits', FOUR, enter(1, 1), enter(1, 3), ['Alpha', 'B', 'et', 'a', 'Gamma'], ['Alpha', 'Bet', 'a', 'Gamma'], ['Alpha', 'B', 'eta', 'Gamma']],
    ['lines pasted in the paragraph joined', FOUR, paste(1, 2, 'one', 'two'), back(1), ['AlphaBeone', 'twota', 'Gamma'], ['AlphaBeta', 'Gamma'], ['Alpha', 'Beone', 'twota', 'Gamma']],
    ['two deletions that overlap', FOUR, del(0, 1, 1, 3), del(1, 1, 2, 2), ['Amma'], ['Alpha', 'Bmma'], ['Aa', 'Gamma']],
  ]
  for (const [name, doc, a, b, both, ...alone] of crossed)
    test(`${name} at the same moment: undone and redone by one, by the other, and by both`, async () => {
      for (const first of orders)
        for (const who of [0, 1])
          await room(doc, 2, async (cs, hub, src) => {
            await race(cs, first, [a, b])
            for (const [step, by, want] of [[undo, who, alone[who]], [redo, who, both], [undo, 1 - who, alone[1 - who]], [undo, who, ['Alpha', 'Beta', 'Gamma']]] as const) {
              step(cs[by])
              await settle(cs)
              await same(cs, [...want, 'End'], hub, src)
            }
          })
    }, 30_000)

  test('typed by the other in one of the paragraphs, before the undo came or after the join: it stays, where it was typed', async () => {
    for (const [step, typed, want] of [
      [back(1), type(1, 1, 'X'), ['Alpha', 'BXeta', 'Gamma', 'End']],
      [enter(1, 2), type(1, 4, 'X'), ['Alpha', 'BetaX', 'Gamma', 'End']],
    ] as [Step, Step, string[]][])
      for (const first of orders)
        await room(FOUR, 2, async (cs, hub, src) => {
          await race(cs, first, [step, typed])
          undo(cs[0])
          await settle(cs)
          await same(cs, want, hub, src)
        })
    await room(FOUR, 2, async (cs, hub, src) => {
      back(1)(cs[0])
      await settle(cs)
      type(0, 7, 'X')(cs[1])
      await settle(cs)
      undo(cs[0])
      await settle(cs)
      await same(cs, ['Alpha', 'BeXta', 'Gamma', 'End'], hub, src)
    })
  })

  test('undone by one while the other changes one of the paragraphs: nothing is there twice, or goes', async () => {
    for (const first of orders)
      for (const [b, want] of [[type(0, 7, 'X'), ['Alpha', 'BeXta', 'Gamma', 'End']], [back(1), ['Alpha', 'BetaGamma', 'End']], [enter(0, 7), ['Alpha', 'Be', 'ta', 'Gamma', 'End']]] as [Step, string[]][])
        await room(FOUR, 2, async (cs, hub, src) => {
          back(1)(cs[0])
          await settle(cs)
          await race(cs, first, [undo, b])
          await same(cs, want, hub, src)
        })
  })

  test('changes of the other in other paragraphs do not keep a step from being undone and redone', async () => {
    for (const first of orders)
      for (const [step, was, did] of [
        [back(1), ['Alpha', 'Beta'], ['AlphaBeta']],
        [enter(0, 2), ['Alpha', 'Beta'], ['Al', 'pha', 'Beta']],
        [paste(0, 5, 'one', 'two'), ['Alpha', 'Beta'], ['Alphaone', 'two', 'Beta']],
      ] as [Step, string[], string[]][])
        await room(FOUR, 2, async (cs, hub, src) => {
          await race(cs, first, [step, all(type(3, 0, 'X'), back(3))])
          await same(cs, [...did, 'GammaXEnd'], hub, src)
          for (const [again, want] of [[undo, was], [redo, did], [undo, was]] as const) {
            again(cs[0])
            await settle(cs)
            await same(cs, [...want, 'GammaXEnd'], hub, src)
          }
        })
  })

  test('the step before one of the same paragraphs: undone as well, whatever the texts look like', async () => {
    const typed = all(type(1, 4, '!'), back1(1, 5))
    // [what a did, in two steps; what b did; the document after one undo, and after two]
    for (const [doc, a, b, both, once, twice] of [
      [body('ab', 'cd'), all(del(0, 1, 0, 2), back(1)), type(1, 2, 'X'), ['acdX'], ['a', 'cdX'], ['ab', 'cdX']],
      [body('ab', 'cd'), all(del(0, 0, 0, 1), back(1)), type(1, 2, 'X'), ['bcdX'], ['b', 'cdX'], ['ab', 'cdX']],
      // (what comes to the place of the text a put in is alike)
      [body('AX', 'Beta'), all(over(0, 1, 0, 2, 'B'), del(0, 1, 1, 0)), typed, ['ABeta'], ['AB', 'Beta'], ['AX', 'Beta']],
      [body('A', 'Beta'), all(type(0, 1, 'B'), del(0, 1, 1, 0)), typed, ['ABeta'], ['AB', 'Beta'], ['A', 'Beta']],
      [body('AX', 'Beta'), all(over(0, 1, 0, 2, 'Beta'), del(0, 1, 1, 0)), typed, ['ABeta'], ['ABeta', 'Beta'], ['AX', 'Beta']],
      [body('AXcd', 'Beta'), all(over(0, 1, 0, 2, 'B'), del(0, 3, 1, 0)), typed, ['ABcBeta'], ['ABcd', 'Beta'], ['AXcd', 'Beta']],
    ] as [string, Step, Step, string[], string[], string[]][])
      for (const first of orders)
        await room(doc, 2, async (cs, hub, src) => {
          await race(cs, first, [a, b])
          await same(cs, both, hub, src)
          for (const [step, want] of [[undo, once], [undo, twice], [redo, once], [redo, both]] as const) {
            step(cs[0])
            await settle(cs)
            await same(cs, want, hub, src)
          }
        })
  }, 30_000)

  test('a list the other made of the paragraphs since stays', async () => {
    // (what the undo of the join brings back is as it was: without)
    for (const [step, twice] of [[enter(0, 2), true], [back(1), false]] as const)
      for (const typed of [true, false])
        await room(FOUR, 2, async (cs, hub, src) => {
          step(cs[0])
          await settle(cs)
          list(0, twice ? 1 : 0)(cs[1])
          if (typed) type(0, 1, 'X')(cs[1])
          await settle(cs)
          cs[0].ed.undo()
          await settle(cs)
          await same(cs, [typed ? 'AXlpha' : 'Alpha', 'Beta', 'Gamma', 'End'], hub, src)
          expect(lists(cs[0])).toBe('bullet - - -')
        })
  })

  test('two steps up to and over a page break, all of it deleted by the other: the file is what the editor shows', async () => {
    for (const first of orders)
      await room(para('ab') + CUT('cd', 'ef') + para('g'), 2, async (cs, hub, src) => {
        await race(cs, first, [all(del(2, 0, 2, 2), back(1)), del(1, 0, 2, 2)])
        for (const k of ['undo', 'undo', 'redo', 'redo'] as const) {
          cs[0].ed[k]()
          await settle(cs)
          const now = said(cs[0].st.blocks)
          expect(now.join('')).toBe('abg')
          await same(cs, now, hub, src)
        }
      })
  })

  /** the paragraphs of the file: text, whether a section ends there, bookmarks */
  const tabs = (xml: string) => [...xml.matchAll(/<w:p[ >].*?<\/w:p>|<w:p\/>/gs)].map(([p]) => ({ text: [...p.matchAll(/<w:t[ >][^<]*?>?([^<>]*)<\/w:t>/g)].map((m) => m[1]).join(''), sect: p.includes('<w:sectPr'), marks: [...p.matchAll(/bookmarkStart[^>]*w:name="(\w+)"/g)].map((m) => m[1]) }))
  const file = async (c: Copy) => tabs(await xmlOf(await c.client.call('save')))

  // the paragraph that ends a section: it has the break in the file, once, after what the editor shows before it
  const SECT = para('Alpha', '<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>') + para('End')
  const breaks = async (cs: Copy[]) => {
    const texts = said(cs[0].st.blocks)
    const [x, y] = await Promise.all(cs.map(file))
    expect(x).toEqual(y)
    expect(x.flatMap((p) => [p.text, ...(p.sect ? ['[sect]'] : [])])).toEqual(texts)
    expect(texts.filter((t) => t === '[sect]').length).toBe(1)
    expect(texts.join('')).toBe('Alpha[sect]End')
  }
  test('a section break is in the file once, where the editor shows it', async () => {
    for (const first of orders)
      for (const who of [0, 1]) {
        await room(SECT, 2, async (cs, hub, src) => {
          enter(0, 2)(cs[0])
          await settle(cs)
          enter(1, 2)(cs[1])
          await settle(cs)
          for (const k of ['undo', 'redo'] as const) {
            cs[who].ed[k]()
            await settle(cs)
            await breaks(cs)
            await same(cs, said(cs[0].st.blocks), hub, src)
          }
        })
        await room(SECT, 2, async (cs, hub, src) => {
          await race(cs, first, [enter(0, 2), enter(0, 4)])
          await breaks(cs)
          for (const k of ['undo', 'redo'] as const) {
            cs[who].ed[k]()
            await settle(cs)
            await breaks(cs)
            await same(cs, said(cs[0].st.blocks), hub, src)
          }
        })
      }
  })

  test('bookmarks go with the text they are at', async () => {
    const mark = (id: number, t: string) => `<w:p><w:bookmarkStart w:id="${id}" w:name="bm${id}"/><w:r><w:t>${t}</w:t></w:r><w:bookmarkEnd w:id="${id}"/></w:p>`
    for (const first of orders)
      for (const who of [0, 1])
        await room(mark(1, 'Alpha') + mark(2, 'Beta') + mark(3, 'Gamma') + para('End'), 2, async (cs, hub, src) => {
          await race(cs, first, [back(1), back(2)])
          for (const k of ['undo', 'redo'] as const) {
            cs[who].ed[k]()
            await settle(cs)
            await same(cs, said(cs[0].st.blocks), hub, src)
            for (const p of await file(cs[0])) expect(p.marks).toEqual(['Alpha', 'Beta', 'Gamma'].flatMap((t, i) => (p.text.includes(t) ? [`bm${i + 1}`] : [])))
          }
        })
  })
})

/**
 * Every place of a small document whose characters are all different: a split or a deletion by each of the two at the same
 * moment. (Of all these the test takes one in `every`.)
 */
describe('collab docx: a step of each at any place', () => {
  /** [x, y) of the text deleted, `|` being the start of a paragraph and `^` a page break, or a split at x */
  type Edit = [x: number, y?: number]
  const place = (c: Copy, g: number): [number, number] => {
    for (const [i, b] of c.st.blocks.entries()) {
      const n = runsText((b as Paragraph).runs as RRun[]).length
      if (g <= n) return [i, g]
      g -= n + 1
    }
    throw new Error('no such place')
  }
  const edit = ([x, y]: Edit): Step => (c) => (y === undefined ? enter(...place(c, x))(c) : del(...place(c, x), ...place(c, y))(c))
  const shown = (blocks: Block[]) => said(blocks).join('|').replaceAll('|^', '^')
  const quick = async (cs: Copy[]) => {
    const end = Date.now() + 10_000
    while (Date.now() < end) {
      await new Promise<void>((r) => setImmediate(r))
      if (cs.some((c) => c.collab.pending || c.collab.status !== 'live' || c.ed.busy) || new Set(cs.map((c) => c.collab.session.rev)).size > 1) continue
      await Promise.all(cs.map((c) => c.collab.session.idle()))
      if (cs.every((c) => !c.collab.pending)) return
    }
    throw new Error('did not settle')
  }

  for (const [name, text, doc, every] of [
    ['four paragraphs', 'ab|cd|ef|gh', body('ab', 'cd', 'ef', 'gh'), 17],
    ['a page break in the second paragraph', 'ab|cd^ef|gh', para('ab') + CUT('cd', 'ef') + para('gh'), 23],
  ] as const)
    test(name, async () => {
      const src = await bareDocx(doc)
      const places = Array.from({ length: text.length + 1 }, (_, i) => i)
      const edits = places.flatMap((x): Edit[] => [[x], ...places.slice(x + 1).map((y): Edit => [x, y])])
      let n = 0
      for (const a of edits)
        for (const b of edits) {
          if (n++ % every) continue
          const want = [...text, '']
            .map((c, i) => {
              const gone = [a, b].some(([x, y]) => y !== undefined && x <= i && i < y)
              return [a, b].map(([x, y]) => (y === undefined && x === i ? '|' : '')).join('') + (gone ? '' : c)
            })
            .join('')
          for (const first of [0, 1]) {
            const hub = new CollabHub()
            const cs = [await join(hub, 'A', src), await join(hub, 'B', src)]
            for (const c of cs) c.wire.ms = 0
            await quick(cs)
            for (const who of [first, 1 - first]) edit([a, b][who])(cs[who])
            await quick(cs)
            const what = `${first ? 'B' : 'A'} first ${JSON.stringify([a, b])}`
            const file = await load(await cs[0].client.call('save'))
            expect([what, ...cs.map((c) => shown(c.st.blocks)), shown(file.st.blocks)]).toEqual([what, want, want, want])
            file.client.destroy()
            for (const c of cs) {
              c.collab.close()
              c.client.destroy()
            }
          }
        }
    }, 60_000)
})

describe('collab docx: ops of other editors', () => {
  const adapter = new DocxCollab(null as never)
  const p = (pid: number, text: string, from?: number) => ({ t: 'p', pid, ps: {}, runs: text ? line(text) : [], ...(from ? { from, orig: [] } : {}) }) as unknown as Paragraph
  const paras = (before: number[], base: string[] | undefined, next: Paragraph[], more: object = {}): DocxOp => ({ t: 'paras', before, next, ...(base ? { base } : {}), ...more }) as DocxOp
  const text = (op: DocxOp | null) => (op?.t === 'paras' ? [op.before, op.next.map((x) => runsText(x.runs as RRun[]))] : op)

  test('an op that does not say what it found (an older one): the last one stays, as before', () => {
    const join = paras([1, 2], undefined, [p(1, 'AlphaBeta')])
    const split = paras([2], ['Beta'], [p(2, 'Be'), p(9, 'ta', 2)])
    expect(text(adapter.transform(join, split))).toEqual([[1, 2], ['AlphaBeta']])
    expect(adapter.transform(split, join)).toMatchObject({ t: 'blocks', before: [], next: [{ pid: 9 }] })
  })

  test('what an op says it replaced is not taken where it cannot be', () => {
    const join = (cuts: unknown) => paras([1, 2], ['ta', 'tax'], [p(1, 'tax')], { cuts })
    const typed: DocxOp = { t: 'text', pid: 2, at: 1, del: 0, ins: line('Z') }
    expect(text(adapter.transform(join([[0, 3, 0]]), typed))).toEqual([[1, 2], ['tZax']])
    const told = text(adapter.transform(join(undefined), typed))
    for (const wrong of [null, 'x', 7, {}, [1], [[0]], [[0, 3]], [[-1, 3, 0]], [[0, 2, 0]], [[0, 3.5, 0]], [[0, '3', 0]], [[0, 99, 0]], [[1e300, 3, 0]], [[0, 3, 1e9]], [[4, 3, 0], [0, 0, 0]], [[NaN, 3, 0]]])
      expect(text(adapter.transform(join(wrong), typed))).toEqual(told)
  })

  test('an op that gives text another look is told as one, of what is left of that text and what was typed in it', () => {
    const op = (at: number, del: number, t: string, look?: boolean): DocxOp => ({ t: 'text', pid: 1, at, del, ins: t ? line(t) : [], ...(look ? { look } : {}) })
    const look = op(0, 3, 'abc', true)
    type Told = [at: number, del: number, ins: string, look: boolean]
    const is = (r: DocxOp | null): Told | false => r?.t === 'text' && [r.at, r.del, runsText(r.ins as RRun[]), !!r.look]
    for (const [prior, later, seen] of [
      [op(4, 1, 'X'), [0, 3, 'abc', true], [0, 3, 'abc', true]],
      // (typed inside: it is of that text too)
      [op(1, 0, 'X'), [0, 4, 'aXbc', true], [0, 4, 'aXbc', true]],
      [op(1, 1, 'X'), [0, 3, 'aXc', true], undefined],
      // (some of its text is gone: it is of what is left)
      [op(2, 2, ''), [0, 2, 'ab', true], undefined],
    ] as [DocxOp, Told, Told | undefined][]) {
      expect(is(adapter.transform(look, prior))).toEqual(later)
      if (seen) expect(is(adapter.transform(look, prior, true))).toEqual(seen)
    }
    // (a peer may say anything)
    const t = performance.now()
    adapter.transform(op(0, 1e9, 'abc', true), op(1, 1, 'X'), true)
    expect(performance.now() - t).toBeLessThan(500)
  })

  test('very many places of one paragraph replaced: no more than a moment', () => {
    const n = 20_000
    const cuts = Array.from({ length: n }, (_, i) => [i * 2, 1, 0])
    const looks = cuts.map((_, i) => ({ t: 'text', text: 'b', s: { b: i % 2 > 0 } }))
    const odd = paras([1], ['ab'.repeat(n)], [{ ...p(1, ''), runs: looks } as unknown as Paragraph], { cuts })
    const typed: DocxOp = { t: 'text', pid: 1, at: 5, del: n, ins: line('x') }
    const t = performance.now()
    adapter.transform(odd, typed)
    adapter.transform(typed, odd)
    expect(performance.now() - t).toBeLessThan(4000)
  })

  test('the order the keys of a look were set in is no other look', () => {
    const [a, b] = [{ b: true, color: 'red' }, { color: 'red', b: true }].map((s) => ({ ...p(1, ''), runs: [{ t: 'text', text: 'ab', s }] }) as unknown as Paragraph)
    expect(relooked([a], [b], [])).toBeUndefined()
    expect(relooked([a], [p(1, 'ab')], [])).toEqual([0, 2])
  })

  test('ops of an odd shape are no reason to stop', () => {
    const good = paras([1, 2], ['Alpha', 'Beta'], [p(1, 'AlphaBeta')])
    for (const odd of [paras([1, 2], ['Alpha'], [p(1, 'x')]), paras([1], ['Alpha'], []), paras([1, 2], [1, 2] as never, [p(1, 'x')]), paras([1, 3], ['Alpha', 'Beta'], [p(1, 'x')]), paras([1], ['other'], [p(1, 'x')]), paras([1], ['Alpha'], [{ ...p(1, 'x'), orig: 5 } as never])]) {
      expect(() => adapter.transform(good, odd)).not.toThrow()
      expect(() => adapter.transform(odd, good)).not.toThrow()
    }
  })

  test('an op of an odd shape does not stop the room, nor the undo', async () => {
    const log = console.error
    console.error = () => {}
    const run = [{ t: 'text', text: 'Alpha' }]
    try {
      for (const op of [null, 7, { t: 'none' }, { t: 'paras', before: null, next: null }, { t: 'paras', before: [1], next: [null] }, { t: 'paras', before: [1], base: ['Alpha'], next: [{ t: 'p', pid: 1, ps: {}, runs: run, orig: 5 }] }])
        await room(FOUR, 2, async (cs) => {
          back(1)(cs[0])
          await settle(cs)
          // (sent by B, whose editor does not know of it)
          const { transport } = cs[1].collab.session as unknown as { transport: MemoryTransport }
          const send = transport.send.bind(transport)
          transport.send = (m) => send(m.t === 'ops' ? { ...m, ops: [op, ...(m.ops as unknown[])] } : m)
          type(1, 0, 'Z')(cs[1])
          await settle(cs)
          transport.send = send
          expect([op, said(cs[0].st.blocks).slice(-2)]).toEqual([op, ['ZGamma', 'End']])
          cs[0].ed.undo()
          await settle(cs)
          type(0, 0, 'Y')(cs[0])
          await settle(cs)
          expect([op, said(cs[0].st.blocks)[0]]).toEqual([op, expect.stringMatching(/^YAlpha/)])
        })
    } finally {
      console.error = log
    }
  })

  test('a paragraph that lost its part after a page break is not written as the file has it', () => {
    const part = (t: string) => ({ ...p(2, t), pb: true }) as Paragraph
    const cut = paras([2, 2], ['Pre', 'Post'], [{ ...p(2, 'Pre'), edited: true }])
    const split = paras([2, 2], ['Pre', 'Post'], [p(2, 'Pre'), part('Post'), p(9, '')])
    for (const r of [adapter.transform(cut, split), adapter.transform(split, cut)]) expect(r?.t === 'paras' && r.next[0]).toMatchObject({ pid: 2, edited: true })
  })

  test('thousands of paragraphs changed by both: no more than a moment', () => {
    const n = 20_000
    const ids = Array.from({ length: n }, (_, i) => i + 1)
    const base = ids.map((i) => `paragraph ${i}`)
    // (each accepted changes all over the text)
    const mine = paras(ids, base, ids.map((i, k) => p(i, base[k] + (k % 2 ? ' one' : ''))))
    const theirs = paras(ids, base, ids.map((i, k) => p(i, (k % 3 ? '' : 'two ') + base[k])))
    const t = performance.now()
    const r = adapter.transform(mine, theirs)
    expect(performance.now() - t).toBeLessThan(3000)
    // (the first of them only the other changed)
    expect(r?.t === 'paras' && r.next.length).toBe(n - 1)
    expect(r?.t === 'paras' && runsText(r.next[2].runs as RRun[])).toBe('two paragraph 4 one')
  })
})
