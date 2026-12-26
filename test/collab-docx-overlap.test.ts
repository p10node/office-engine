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
import type { Block, Inline, Paragraph, Table } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { relooked, type Theirs } from '../src/react/docx/merge'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { idsTwice } from './collab-fuzz-docx'
import { bareDocx, para, table } from './docx-builder'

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

  // equal characters on both sides: the texts do not say which went (the second case of #149)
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

describe('collab docx: a change of paragraphs and one of their look at the same moment', () => {
  test('a paragraph made a list item while the other splits it, or joins the next one to it: both stand', async () => {
    for (const first of [[0, 1], [1, 0]])
      for (const [step, want, items] of [[enter(1, 2), ['Alpha', 'Be', 'ta', 'Gamma', 'End'], [1, 2]], [back(2), ['Alpha', 'BetaGamma', 'End'], [1]]] as const)
        await room(FOUR, 2, async (cs, hub, src) => {
          await race(cs, first, [list(1), step])
          await same(cs, [...want], hub, src)
          for (const c of cs) expect(c.st.blocks.flatMap((b, i) => ((b as Paragraph).lst ? [i] : []))).toEqual([...items])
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

describe('collab docx: undo and redo after two changed the same paragraphs', () => {
  type Undone = [name: string, doc: string, a: Step, b: Step, both: string[], aUndone: string[], bUndone: string[]]
  // (a step whose paragraph is in another by now is left out)
  const cases: Undone[] = [
    ['two joins', FOUR, back(1), back(2), ['AlphaBetaGamma', 'End'], ['Alpha', 'BetaGamma', 'End'], ['AlphaBetaGamma', 'End']],
    ['a split and a join', FOUR, enter(0, 2), back(1), ['Al', 'phaBeta', 'Gamma', 'End'], ['AlphaBeta', 'Gamma', 'End'], ['Al', 'pha', 'Beta', 'Gamma', 'End']],
    ['a split of the paragraph joined', FOUR, enter(1, 2), back(1), ['AlphaBe', 'ta', 'Gamma', 'End'], ['AlphaBe', 'ta', 'Gamma', 'End'], ['Alpha', 'Be', 'ta', 'Gamma', 'End']],
    ['two splits', FOUR, enter(1, 1), enter(1, 3), ['Alpha', 'B', 'et', 'a', 'Gamma', 'End'], ['Alpha', 'Bet', 'a', 'Gamma', 'End'], ['Alpha', 'B', 'et', 'a', 'Gamma', 'End']],
    ['lines pasted in the paragraph joined', FOUR, paste(1, 2, 'one', 'two'), back(1), ['AlphaBeone', 'twota', 'Gamma', 'End'], ['AlphaBeone', 'twota', 'Gamma', 'End'], ['Alpha', 'Beone', 'twota', 'Gamma', 'End']],
  ]
  for (const [name, doc, a, b, merged, aUndone, bUndone] of cases)
    test(name, async () => {
      for (const first of [[0, 1], [1, 0]])
        for (const [who, want] of [[0, aUndone], [1, bUndone]] as const)
          await room(doc, 2, async (cs, hub, src) => {
            await race(cs, first, [a, b])
            cs[who].ed.undo()
            await settle(cs)
            await same(cs, want, hub, src)
            cs[who].ed.redo()
            await settle(cs)
            await same(cs, merged, hub, src)
            // both at the same moment: one of the two may be left out
            cs[who].ed.undo()
            cs[1 - who].ed.undo()
            await settle(cs)
            const now = said(cs[0].st.blocks)
            expect(now.join('').replace(/one|two/g, '')).toBe('AlphaBetaGammaEnd')
            await same(cs, now, hub, src)
          })
    }, 30_000)

  test('the undo of a join does not bring back text the other deleted, or moved to a paragraph of theirs', async () => {
    for (const first of [[0, 1], [1, 0]]) {
      await room(body('Alpha', '', 'Beta', 'End'), 2, async (cs, hub, src) => {
        await race(cs, first, [back(2), all(enter(2, 0), type(3, 0, 'X'))])
        await same(cs, ['Alpha', '', 'XBeta', 'End'], hub, src)
        cs[0].ed.undo()
        await settle(cs)
        const now = said(cs[0].st.blocks)
        expect(now.join('')).toBe('AlphaXBetaEnd')
        await same(cs, now, hub, src)
      })
      await room(para('Alpha') + CUT('Pre', 'Post') + para('End'), 2, async (cs, hub, src) => {
        await race(cs, first, [back(1), del(1, 0, 2, 4)])
        const now = said(cs[0].st.blocks)
        expect(now.join('')).toBe('AlphaEnd')
        await same(cs, now, hub, src)
        cs[0].ed.undo()
        await settle(cs)
        const then = said(cs[0].st.blocks)
        expect(then.join('')).toBe('AlphaEnd')
        await same(cs, then, hub, src)
      })
    }
  })
})

describe('collab docx: an undo that takes nothing of the other person along, or is left out', () => {
  const orders = [[0, 1], [1, 0]]
  const lists = (c: Copy) => c.st.blocks.map((b) => (b as Paragraph).lst ?? '-').join(' ')
  const tabs = (xml: string) => [...xml.matchAll(/<w:p[ >].*?<\/w:p>|<w:p\/>/gs)].map(([p]) => ({ text: [...p.matchAll(/<w:t[ >][^<]*?>?([^<>]*)<\/w:t>/g)].map((m) => m[1]).join(''), sect: p.includes('<w:sectPr'), marks: [...p.matchAll(/bookmarkStart[^>]*w:name="(\w+)"/g)].map((m) => m[1]) }))
  const file = async (c: Copy) => tabs(await xmlOf(await c.client.call('save')))

  test('two deletions that overlap: no text of the two mixed', async () => {
    for (const first of orders)
      for (const who of [0, 1])
        await room(FOUR, 2, async (cs, hub, src) => {
          await race(cs, first, [del(0, 1, 1, 3), del(1, 1, 2, 2)])
          await same(cs, ['Amma', 'End'], hub, src)
          cs[who].ed.undo()
          await settle(cs)
          await same(cs, ['Amma', 'End'], hub, src)
        })
  })

  test('a list the other made of the paragraphs since stays', async () => {
    for (const [step, twice] of [[enter(0, 2), true], [back(1), false]] as const)
      for (const typed of [true, false])
        await room(FOUR, 2, async (cs, hub, src) => {
          step(cs[0])
          await settle(cs)
          list(0, twice ? 1 : 0)(cs[1])
          if (typed) type(0, 1, 'X')(cs[1])
          await settle(cs)
          const was = [said(cs[0].st.blocks), lists(cs[0])] as const
          expect(was[1]).toContain('bullet')
          cs[0].ed.undo()
          await settle(cs)
          await same(cs, was[0], hub, src)
          expect(lists(cs[0])).toBe(was[1])
        })
  })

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

  test('a bookmark whose text goes behind a page break is with that paragraph', async () => {
    const marked = '<w:p><w:bookmarkStart w:id="1" w:name="bm1"/><w:r><w:t>Gamma</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
    for (const first of orders)
      await room(CUT('Pre', 'Post') + marked + para('End'), 2, async (cs, hub, src) => {
        await race(cs, first, [back(1), back(2)])
        await same(cs, ['PrePostGamma', 'End'], hub, src)
        cs[0].ed.undo()
        await settle(cs)
        await same(cs, ['Pre', '^PostGamma', 'End'], hub, src)
        expect((await file(cs[0])).map((p) => p.marks)).toEqual([['bm1'], []])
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

  test('a join undone after the other took the part after the page break, or split it off: not back in the file', async () => {
    for (const [b, want] of [[del(0, 2, 1, 2), ['ab', 'cd', 'g']], [enter(0, 2), ['ab', 'cd', '', '^ef', 'g']]] as const)
      await room(para('ab') + CUT('cd', 'ef') + para('g'), 2, async (cs, hub, src) => {
        del(0, 2, 1, 2)(cs[0])
        await settle(cs)
        b(cs[1])
        await settle(cs)
        cs[0].ed.undo()
        await settle(cs)
        await same(cs, [...want], hub, src)
      })
  })

  test('however the file writes the page break, in the body and in a cell', async () => {
    const cellOf = (c: Copy) => (c.st.blocks[0] as Table).rows[0].cells[0].blocks
    for (const br of ["<w:br w:type='page'/>", '<w:br w:type = "page" ></w:br>', '<x:br xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" x:type="page"/>'])
      for (const cell of [false, true]) {
        const doc = para('ab') + CUT('cd', 'ef').replace('<w:br w:type="page"/>', br) + para('g')
        const to = (a: number, o: number, b = a, p = o): Sel => (cell ? { a: { pa: `0.0.0.${a}`, o }, f: { pa: `0.0.0.${b}`, o: p } } : at(a, o, b, p))
        await room(cell ? table([['#']]).replace(para('#'), doc) + para('End') : doc, 2, async (cs) => {
          const blocks = (c: Copy) => (cell ? cellOf(c) : c.st.blocks)
          opDelete(cs[0].ed, to(0, 2, 1, 2))
          await settle(cs)
          opEnter(cs[1].ed, to(0, 2))
          await settle(cs)
          cs[0].ed.undo()
          await settle(cs)
          for (const c of cs) {
            expect(said(blocks(c))).toEqual(['ab', 'cd', '', '^ef', 'g'])
            const again = await load(await c.client.call('save'))
            expect(said(cell ? ((again.st.blocks[0] as Table).rows[0].cells[0].blocks as Block[]) : again.st.blocks)).toEqual(['ab', 'cd', '', '^ef', 'g'])
            again.client.destroy()
          }
        })
      }
  })

  test('text typed anew is not taken along either after a step of ones own in between, made before that or after', async () => {
    const undo: Step = (c) => c.ed.undo()
    const own = type(1, 1, 'T')
    const [gone, anew] = [del(0, 1, 0, 2), type(0, 1, 'X')]
    for (const order of [[[1, gone], [1, anew], [0, own], [0, undo]], [[0, own], [0, undo], [1, gone], [1, anew]], [[0, own], [1, gone], [1, anew], [0, undo]]] as [number, Step][][])
      await room(body('ab', 'cd'), 2, async (cs, hub, src) => {
        for (const [who, step] of [[0, paste(0, 1, 'X', 'Y')], ...order, [0, undo]] as [number, Step][]) {
          step(cs[who])
          await settle(cs)
        }
        await same(cs, ['aX', 'Yb', 'cd'], hub, src)
      })
    // (text before the place where they joined the paragraph to the next is put back; an Enter of theirs is no text)
    const redo: Step = (c) => c.ed.redo()
    for (const [doc, steps, want] of [
      [body('ab', 'cd'), [[0, paste(0, 2, 'X')], [0, type(0, 0, 'T')], [0, undo], [0, undo], [1, del(0, 1, 1, 2)], [0, redo], [0, redo]], ['TaX']],
      [para('ab') + CUT('c', 'd'), [[0, del(0, 1, 0, 2)], [1, del(0, 1, 1, 1)], [0, type(1, 1, 'T')], [0, undo], [0, undo]], ['ab', '^d']],
      [body('ab', 'cd'), [[0, enter(0, 1)], [0, type(1, 0, 'T')], [0, undo], [1, enter(1, 1)], [0, undo]], ['ab', '', 'cd']],
      // (they took out what was around the place of the redone T)
      [body('abcd', 'ef'), [[0, paste(0, 3, 'X')], [0, type(0, 5, 'T')], [0, undo], [1, del(0, 4, 1, 2)], [0, undo], [0, redo], [0, redo]], ['abcXT']],
    ] as [string, [number, Step][], string[]][])
      await room(doc, 2, async (cs, hub, src) => {
        for (const [who, step] of steps) {
          step(cs[who])
          await settle(cs)
        }
        await same(cs, want, hub, src)
      })
  })

  test('a step in the part after a page break is taken back and made again when the others changed only what is after it', async () => {
    const doc = CUT('ab', 'cde') + para('fg')
    const cellOf = (blocks: Block[]) => (blocks[0] as Table).rows[0].cells[0].blocks as Block[]
    for (const cell of [false, true]) {
      const to = (p: number, o: number, q = o): Sel => (cell ? { a: { pa: `0.0.0.${p}`, o }, f: { pa: `0.0.0.${p}`, o: q } } : at(p, o, p, q))
      const put = (p: number, o: number, ...ls: string[]): Step => (c) => opInsertRuns(c.ed, to(p, o), ls.map(line))
      const typed = (p: number, o: number, t: string): Step => (c) => opInsert(c.ed, to(p, o), t)
      const gone: Step = (c) => opDelete(c.ed, to(1, 0, 1))
      const [undo, redo]: Step[] = [(c) => c.ed.undo(), (c) => c.ed.redo()]
      for (const [steps, want] of [
        [[[0, gone], [0, typed(1, 0, 'T')], [0, undo], [1, put(1, 1, 'M', 'N')], [0, undo]], ['ab', '^cdM', 'Ne', 'fg']],
        [[[0, typed(0, 1, 'X')], [0, typed(1, 0, 'T')], [0, undo], [1, put(1, 1, 'M', 'N')], [0, undo], [0, redo], [0, redo]], ['aXb', '^TcM', 'Nde', 'fg']],
        // (right at the place of the step)
        [[[0, gone], [1, put(1, 0, 'M', 'N')], [0, undo]], ['ab', '^cM', 'Nde', 'fg']],
      ] as [[number, Step][], string[]][])
        await room(cell ? table([['#']]).replace(para('#'), doc) + para('End') : doc, 2, async (cs, hub, src) => {
          for (const [who, step] of steps) {
            step(cs[who])
            await settle(cs)
          }
          if (!cell) return same(cs, want, hub, src)
          for (const c of cs) {
            expect(said(cellOf(c.st.blocks))).toEqual(want)
            const again = await load(await c.client.call('save'))
            expect(said(cellOf(again.st.blocks))).toEqual(want)
            again.client.destroy()
          }
        })
    }
  })

  test('several steps of the others that are plain typing as one do not keep a step from being taken back or made again', async () => {
    const blocksOf = (blocks: Block[], cell: boolean) => (cell ? ((blocks[0] as Table).rows[0].cells[0].blocks as Block[]) : blocks)
    const SPLIT = CUT('ab', 'cdef') + para('gh')
    /** A's step and one of its own taken back, two of theirs, then `then`; the part of `^cdef` is `p` */
    const cases = (cell: boolean) => {
      const to = (p: number, o: number, b = p, q = o): Sel => (cell ? { a: { pa: `0.0.0.${p}`, o }, f: { pa: `0.0.0.${b}`, o: q } } : at(p, o, b, q))
      const put = (p: number, o: number, ...ls: string[]): Step => (c) => opInsertRuns(c.ed, to(p, o), ls.map(line))
      const typed = (p: number, o: number, t: string): Step => (c) => opInsert(c.ed, to(p, o), t)
      const cut = (p: number, o: number, q: number): Step => (c) => opDelete(c.ed, to(p, o, p, q))
      const split = (p: number, o: number): Step => (c) => opEnter(c.ed, to(p, o))
      const join = (p: number): Step => (c) => opBackspace(c.ed, to(p, 0))
      const [undo, redo]: Step[] = [(c) => c.ed.undo(), (c) => c.ed.redo()]
      const gone = (p: number): [number, Step][] => [[0, cut(p, 2, 3)], [0, typed(p, 0, 'T')], [0, undo]]
      return [
        [SPLIT, [...gone(1), [1, put(1, 0, 'M', 'N')], [1, join(2)], [0, undo]], ['ab', '^MNcdef', 'gh']],
        [body('cdef', 'gh'), [...gone(0), [1, put(0, 0, 'M', 'N')], [1, join(1)], [0, undo]], ['MNcdef', 'gh']],
        [SPLIT, [[0, typed(0, 1, 'X')], [0, typed(1, 2, 'T')], [0, undo], [1, put(1, 0, 'M', 'N')], [1, join(2)], [0, undo], [0, redo], [0, redo]], ['aXb', '^MNcdTef', 'gh']],
        // (one each of two others)
        [SPLIT, [...gone(1), [1, put(1, 0, 'M', 'N')], [2, join(2)], [0, undo]], ['ab', '^MNcdef', 'gh']],
        // (typing, an Enter, the join; and a step of one's own between theirs)
        [SPLIT, [...gone(1), [1, typed(1, 0, 'Q')], [1, split(1, 1)], [1, join(2)], [0, undo]], ['ab', '^Qcdef', 'gh']],
        [SPLIT, [[0, cut(1, 2, 3)], [1, put(1, 0, 'M', 'N')], [0, typed(0, 1, 'T')], [1, join(2)], [0, undo], [0, undo]], ['ab', '^MNcdef', 'gh']],
        // (joined and split again elsewhere: the text goes where it was, before that of the other)
        [body('ab', 'cd', 'gh'), [[0, cut(0, 1, 2)], [0, typed(0, 0, 'T')], [0, undo], [1, join(1)], [1, split(0, 2)], [0, undo]], ['abc', 'd', 'gh']],
      ] as [string, [number, Step][], string[]][]
    }
    for (const cell of [false, true])
      for (const [doc, steps, want] of cases(cell))
        // (whoever came to the document first)
        for (const first of [0, 1])
          await room(cell ? table([['#']]).replace(para('#'), doc) + para('End') : doc, 3, async (cs, hub, src) => {
            for (const [who, step] of steps) {
              step(cs[(who + first) % 3])
              await settle(cs)
            }
            if (!cell) return same(cs, want, hub, src)
            for (const c of cs) {
              expect(said(blocksOf(c.st.blocks, cell))).toEqual(want)
              const again = await load(await c.client.call('save'))
              expect(said(blocksOf(again.st.blocks, cell))).toEqual(want)
              again.client.destroy()
            }
          })
  })

  test('typed over by one while two type in it, undone: what they typed is next to an emoji, not in it', async () => {
    const over = (z: number): Step => (c) => opInsert(c.ed, at(0, 0, 0, z), 'x')
    for (const [doc, typed, undone] of [['a😁b', 'yxt', 'ya😁tb'], ['a😁b😆c', 'yxt', 'ya😁tb😆c']])
      await room(para(doc), 3, async (copies, hub, src) => {
        await race(copies, [0, 1, 2], [over(doc.length), type(0, 0, 'y'), type(0, 3, 't')])
        await same(copies, [typed], hub, src)
        copies[0].ed.undo()
        await settle(copies)
        await same(copies, [undone], hub, src)
        copies[0].ed.redo()
        await settle(copies)
        await same(copies, [typed], hub, src)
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

  test('typing in one step before and over text the other typed in, undone: theirs is where they typed it', async () => {
    const over = (a: number, b: number, t: string): Step => (c) => opInsert(c.ed, at(0, a, 0, b), t, { label: 'type' })
    for (const [o, bold, undone] of [[2, false, 'abQcd'], [2, true, 'abQcd'], [3, false, 'abcQd'], [3, true, 'abcQd']] as const)
      await room(para('abcd'), 2, async (copies, hub, src) => {
        await race(copies, [0, 1], [
          all(over(2, 2, 'X'), over(2, 5, 'Y'), over(3, 3, 'Z')),
          all(...(bold ? [((c) => ((c.ed.input.lastSel = at(0, 0, 0, 4)), c.ed.toggle('b'))) as Step] : []), type(0, o, 'Q')),
        ])
        for (const [k, want] of [['', 'abYZQ'], ['undo', undone], ['redo', 'abYZQ'], ['undo', undone]] as const) {
          if (k) copies[0].ed[k]()
          await settle(copies)
          await same(copies, [want], hub, src)
        }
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

  test('two steps of typing over in one, undone: what the other typed behind the text is behind it still', async () => {
    for (const first of [[0, 1], [1, 0]])
      await room(para('ab'), 2, async (copies, hub, src) => {
        await race(copies, first, [(c) => (opInsert(c.ed, at(0, 0, 0, 2), 'X', { label: 'type' }), opInsert(c.ed, at(0, 0, 0, 1), 'Y', { label: 'type' })), type(0, 2, 'Z')])
        await same(copies, ['YZ'], hub, src)
        copies[0].ed.undo()
        await settle(copies)
        await same(copies, ['abZ'], hub, src)
      })
  })

  test('steps in one paragraph changed at the same moment: only what gives back text they deleted too is left out', async () => {
    // `+1p`: p typed at 1, `-1,3`: that deleted, `=0,2u`: u typed over it, `*0,2`: that made bold; places in characters
    const edits = (l: string, cs: string[]): Step => (c) => {
      let now = [...cs]
      for (const [, k, x, y, t] of l.matchAll(/([-+=*])(\d)(?:,(\d))?(\S*)/gu)) {
        const [from, to] = [x, y ?? x].map((n) => Math.min(Number(n), now.length))
        if (k !== '+' && from === to) continue
        const off = (n: number) => now.slice(0, n).join('').length
        const sel = at(0, off(from), 0, off(to))
        if (k === '*') {
          c.ed.input.lastSel = sel
          c.ed.toggle('b')
          continue
        }
        if (k === '-') opDelete(c.ed, sel)
        else opInsert(c.ed, sel, t)
        now = [...now.slice(0, from), ...(t ? [t] : []), ...now.slice(to)]
        // (each a step of its own)
        for (const e of c.ed['history']) e.t = 0
      }
    }
    for (const cs of [['a', 'b', 'c'], ['a', '😁', 'b']])
      for (const [a, b, first, ...want] of [
        // (another look is no deletion)
        ['+1p', '*0,2', 0, 'apbc', 'abc'],
        ['=0,2p', '*0,2', 0, 'pc', 'abc'],
        ['=1,3p', '*1,3', 0, 'ap', 'abc'],
        ['+2p', '*0,3', 0, 'abpc', 'abc'],
        ['=1,2p -2,3', '*1,3', 1, 'ap', 'apc', 'abc'],
        ['=0,2p', '*0,3 =2,3v', 1, 'pv', 'abv'],
        // (a step before the one undone deleted some of what they deleted)
        ['-0,1 =2,3q +2r', '-1,2 =0,2v', 0, 'vr', 'v'],
        ['-1,3 +1q', '=0,2u', 1, 'uq', 'u'],
        ['-0,2 =0,1q', '-0,1', 1, 'q', 'c'],
        ['-0,2 -0,1', '+0u =1,3v', 0, 'uv', 'uvc'],
        // (the step did: it would bring back what they deleted)
        ['-0,2', '-1,2', 0, 'c', 'c'],
        ['-1,2', '*1,2 -1,2 -0,2', 0, '', ''],
        ['-0,2 *0,1 -0,1', '-1,3 +1v', 1, 'v', 'v'],
      ] as [string, string, number, ...string[]][])
        await room(para(cs.join('')), 2, async (copies, hub, src) => {
          const text = (t: string) => [...t].map((x) => cs['abc'.indexOf(x)] ?? x).join('')
          await race(copies, first ? [1, 0] : [0, 1], [edits(a, cs), edits(b, cs)])
          for (const [i, t] of want.entries()) {
            if (i) copies[0].ed.undo()
            await settle(copies)
            for (const c of copies) expect([a, b, i, ...said(c.st.blocks)]).toEqual([a, b, i, text(t)])
          }
          await same(copies, [text(want[want.length - 1])], hub, src)
        })
  })

  test('text the other took out and typed anew is theirs: the step is left out, unless they undid it', async () => {
    const b = [{ t: 'text', text: 'X', s: { b: true }, d: { b: true } } as unknown as RRun & Inline]
    const paged = para('ab') + CUT('c', 'd')
    for (const typed of [line('X'), b])
      for (const [doc, a, x, want] of [
        [body('ab', 'cd'), paste(0, 1, 'X', 'Y'), at(0, 1, 0, 2), ['aX', 'Yb', 'cd']],
        // (a paragraph a page break cuts is changed as a whole)
        [paged, all(paste(1, 0, 'Y', 'X')), at(2, 0, 2, 1), ['ab', 'Y', 'Xc', '^d']],
      ] as [string, Step, Sel, string[]][])
        await room(doc, 2, async (cs, hub, src) => {
          const step = async (f: () => void) => (f(), await settle(cs))
          await step(() => a(cs[0]))
          await same(cs, want, hub, src)
          await step(() => opDelete(cs[1].ed, x))
          await step(() => opInsertRuns(cs[1].ed, { a: x.a, f: x.a }, [typed]))
          await step(() => cs[0].ed.undo())
          await same(cs, want, hub, src)
        })
    // (a step that only puts back, all being as it left it: there is one place for it)
    await room(body('ab', 'cd', 'ef'), 2, async (cs, hub, src) => {
      const step = async (f: () => void) => (f(), await settle(cs))
      await step(() => del(0, 0, 0, 1)(cs[0]))
      await step(() => del(0, 0, 2, 1)(cs[1]))
      await step(() => paste(0, 0, 'b', 'cd', 'e')(cs[1]))
      await step(() => cs[0].ed.undo())
      await same(cs, ['ab', 'cd', 'ef'], hub, src)
    })
    // (a redo of the typing puts in the typed one, one of the deletion that is undone again leaves nothing of it)
    for (const [keys, want] of [[['undo', 'redo'], ['aX', 'Yb', 'cd']], [['undo', 'undo', 'redo', 'undo'], ['ab', 'cd']]] as const)
      await room(body('ab', 'cd'), 2, async (cs, hub, src) => {
        const step = async (f: () => void) => (f(), await settle(cs))
        await step(() => paste(0, 1, 'X', 'Y')(cs[0]))
        await step(() => del(0, 1, 0, 2)(cs[1]))
        await step(() => type(0, 1, 'X')(cs[1]))
        for (const k of keys) await step(() => cs[1].ed[k]())
        await step(() => cs[0].ed.undo())
        await same(cs, [...want], hub, src)
      })
  })

  test('one undoes a join, the other a deletion there: the text goes to its own paragraph, or the step is left out', async () => {
    const undo = (who: number) => [who, (c: Copy) => c.ed.undo()] as const
    const DOC = body('ab', 'cd', 'ef', 'gh')
    for (const [doc, steps, want] of [
      [DOC, [[0, back(2)], [1, del(1, 2, 2, 1)], undo(0), undo(1)], ['ab', 'cd', 'h']],
      [DOC, [[0, back(1)], [1, del(0, 2, 0, 3)], undo(1), undo(0)], ['ab', 'cd', 'ef', 'gh']],
      [para('ab') + CUT('cd', 'ef') + para('gh'), [[0, back(2)], [1, del(1, 2, 2, 1)], undo(0), undo(1)], ['ab', 'cd', '^h']],
    ] as [string, [number, Step][], string[]][])
      await room(doc, 2, async (cs, hub, src) => {
        for (const [who, step] of steps) {
          step(cs[who])
          await settle(cs)
        }
        await same(cs, want, hub, src)
      })
  })

  test('two steps, and an Enter of the other at the end of what they are of: both are undone', async () => {
    for (const [doc, a, b, want] of [
      [body('ab', 'cdef', 'gh'), all(enter(1, 3), del(0, 0, 2, 0)), enter(1, 4), ['ab', 'cdef', '', 'gh']],
      [para('ab') + CUT('cd', 'ef') + para('gh'), all(enter(2, 1), del(0, 0, 3, 0)), enter(2, 2), ['ab', 'cd', '^ef', '', 'gh']],
    ] as const)
      for (const first of orders)
        await room(doc, 2, async (cs, hub, src) => {
          await race(cs, first, [a, b])
          await same(cs, ['f', '', 'gh'], hub, src)
          for (const _ of 'aa') {
            cs[0].ed.undo()
            await settle(cs)
          }
          await same(cs, [...want], hub, src)
        })
  })

  test('one or two steps of each at the same moment, over several paragraphs: all the steps of one are undone and redone', async () => {
    // `+1p`: p typed at 1, `^1` Enter, `<3` Backspace after 3, `-1,3`: that deleted, `=0,2u`: u typed over it, `*0,2`: that made bold; places in all of the text
    const moves = (l: string): Step => (c) => {
      const place = (g: number): [number, number] => {
        const row = c.st.blocks.findIndex((b) => (g -= runsText((b as Paragraph).runs as RRun[]).length + 1) < 0)
        return [row, g + 1 + runsText((c.st.blocks[row] as Paragraph).runs as RRun[]).length]
      }
      for (const [, k, x, y, t] of l.matchAll(/([-+=*^<])(\d+)(?:,(\d+))?(\S*)/g)) {
        const [p, o] = place(Number(x))
        const [q, e] = place(Number(y ?? x))
        if (k === '^') enter(p, o)(c)
        else if (k === '<') back(p + 1)(c)
        else if (k === '-') del(p, o, q, e)(c)
        else if (k !== '*') opInsert(c.ed, at(p, o, q, e), t)
        else {
          c.ed.input.lastSel = at(p, o, q, e)
          c.ed.toggle('b')
        }
        for (const x of c.ed['history']) x.t = 0
      }
    }
    for (const [doc, a, b, firsts, ...want] of [
      ['abcd|efg', '^4 -5,9', '^4', [0, 1], 'abcd||', 'abcd|||efg', 'abcd||efg'],
      // (the look of what is around it does not matter for where it goes)
      ['abc', '*2,3 -2,3', '*0,2 ^1', [0, 1], 'a|b', 'a|bc'],
      ['abc', '*0,3 -2,3', '*0,2 ^1', [0, 1], 'a|b', 'a|bc'],
      // (typed next to what a step of one's own took out: before that)
      ['abc|de|f', '-0,5 -0,1', '+1Q', [0], 'Q|f', 'Qe|f'],
      ['aab|ab|a', '-0,1', '-2,4 +0R', [0], 'Raab|a', 'Raaab|a'],
      // (… unless a step before that took out what was around it: theirs was before what came after)
      ['abc', '-1,3 +1T -1,2', '=1,2Q', [0], 'aQ', 'aQT'],
      // (they only took out other text; or theirs is all after what the step is of)
      ['abc|de|f', '=0,4T -2,3', '-6,8', [1], 'Td', 'Tde', 'abc|de'],
      ['abc|de|f', '=1,2T -0,2', '-3,5', [1], 'ce|f', 'aTce|f', 'abce|f'],
      // (they deleted it too: it does not come back)
      ['abc|de|f', '-3,6 <3', '^3 -4,9', [0], 'abc|', 'abc|', 'abc|'],
      // (the place at the end of a part they joined to the next is not known after a step of one's own that is still there)
      ['ab|cd^ef|gh', '-4,5 -5,8', '-5,8', [0, 1], 'ab|cgh', 'ab|cgh', 'ab|cgh'],
      // (what they did is known without the later step too: it was in the middle of what the earlier one gives back)
      ['ab||cd', '-1,3 ^1', '^2', [0, 1], 'a|||cd', 'a||cd', 'ab|||cd'],
      ['ab||cd', '=1,3T +1U', '^2', [0, 1], 'aUT||cd', 'aT||cd', 'ab|||cd'],
      ['abc|de|f', '-3,8', '+4Q +4R', [1], 'abcRQ', 'abc|RQde|f'],
      ['abc|de|f', '=2,4T', '^3 +5R', [0], 'abT|Rde|f', 'abc||Rde|f'],
      // (… where the later step gave what is around it another look)
      ['ab||cd', '-2,6 *0,2', '^4', [0], 'ab|', 'ab|', 'ab|||cd'],
      ['abcd|efg', '=1,5T *2,3', '^4', [0], 'aT|efg', 'aT|efg', 'abcd||efg'],
    ] as [string, string, string, number[], ...string[]][])
      for (const first of firsts)
        // (someone else looks on; or A was away meanwhile, and once more before the undo)
        for (const mode of ['', 'three', 'away'])
          await room(doc.split('|').map((t) => (t.includes('^') ? CUT(t.split('^')[0], t.split('^')[1]) : para(t))).join(''), mode === 'three' ? 3 : 2, async (cs, hub, src) => {
            const { transport } = cs[0].collab.session as unknown as { transport: MemoryTransport }
            const now = (i: number) => cs.forEach((c) => expect([a, b, first, mode, i, said(c.st.blocks).join('|')].join(' ; ')).toEqual([a, b, first, mode, i, want[i]].join(' ; ')))
            if (mode === 'away' && first) {
              transport.drop()
              moves(b)(cs[1])
              await settle([cs[1]])
              moves(a)(cs[0])
              transport.connect()
              await settle(cs)
            } else await race(cs, first ? [1, 0] : [0, 1], [moves(a), moves(b), () => {}])
            if (mode === 'away') {
              transport.drop()
              transport.connect()
              await settle(cs)
            }
            now(0)
            for (let i = 1; i < want.length; i++) {
              cs[0].ed.undo()
              await settle(cs)
              now(i)
            }
            if (want[0] === want[1]) return
            await same(cs, want[want.length - 1].split('|'), hub, src)
            for (let i = want.length - 2; i >= 0; i--) {
              cs[0].ed.redo()
              await settle(cs)
              now(i)
            }
          })
  }, 30_000)

  test('a step after one that was left out, or undone, is judged by what the others did without that one, in the body and in a cell', async () => {
    type To = (a: number, o: number, b?: number, p?: number) => Sel
    for (const [doc, a, b, ...want] of [
      // (their X was gone already when the first of the two undos was left out: no redo brings it back)
      [['ab', 'cd'], [(c, to) => opInsert(c.ed, to(0, 2), 'X'), (c, to) => opDelete(c.ed, to(0, 2, 1, 2))], (c, to) => opDelete(c.ed, to(1, 1, 1, 2)), 'ab', 'ab', 'ab', 'ab', 'ab'],
      [['ab', 'cb'], [(c, to) => opDelete(c.ed, to(0, 1, 0, 2)), (c, to) => opInsert(c.ed, to(0, 1), 'X')], (c, to) => opDelete(c.ed, to(0, 2, 1, 1)), 'aXb', 'ab', 'abb', 'ab', 'aXb'],
    ] as [string[], ((c: Copy, to: To) => void)[], (c: Copy, to: To) => void, ...string[]][])
      for (const cell of [false, true])
        for (const first of orders)
          await room(cell ? table([['#']]).replace(para('#'), body(...doc)) + para('End') : body(...doc), 2, async (cs) => {
            const to: To = (a, o, b = a, p = o) => (cell ? { a: { pa: `0.0.0.${a}`, o }, f: { pa: `0.0.0.${b}`, o: p } } : at(a, o, b, p))
            const text = (st: DocState) => said(cell ? (st.blocks[0] as Table).rows[0].cells[0].blocks : st.blocks).join('|')
            const did = (c: Copy) => {
              for (const step of a) {
                step(c, to)
                for (const x of c.ed['history']) x.t = 0
              }
            }
            await race(cs, first, [did, (c) => b(c, to)])
            const got = [cs.map((c) => text(c.st))]
            for (const k of ['undo', 'undo', 'redo', 'redo'] as const) {
              cs[0].ed[k]()
              await settle(cs)
              got.push(cs.map((c) => text(c.st)))
              for (const c of cs) {
                const again = await load(await c.client.call('save'))
                expect(text(again.st)).toBe(text(c.st))
                again.client.destroy()
              }
            }
            expect(got).toEqual(want.map((t) => [t, t]))
          })
  }, 30_000)

  test('text the other pasted with another look since is in no step\'s way', async () => {
    const bold = (p: number, o: number, t: string): Step => (c) => opInsertRuns(c.ed, at(p, o), [[{ ...line(t)[0], s: { b: true }, d: { b: true } } as RRun]])
    for (const [a, b, was, want] of [
      [del(0, 1, 1, 0), bold(0, 0, 'X'), ['Xacd'], ['Xab', 'cd']],
      [del(0, 1, 1, 1), bold(0, 2, 'X'), ['adX'], ['ab', 'cdX']],
    ] as [Step, Step, string[], string[]][])
      await room(body('ab', 'cd'), 2, async (cs, hub, src) => {
        const now = async (texts: string[]) => {
          await settle(cs)
          await same(cs, texts, hub, src)
          for (const c of cs) expect((c.st.blocks as Paragraph[]).flatMap((p) => p.runs.flatMap((r) => (r.t === 'text' && r.s?.b ? [r.text] : [])))).toEqual(['X'])
        }
        a(cs[0])
        await settle(cs)
        b(cs[1])
        await now(was)
        cs[0].ed.undo()
        await now(want)
        cs[0].ed.redo()
        await now(was)
      })
  })

  test('a paragraph made a list item, and Enter at its end: both are items', async () => {
    for (const first of orders)
      for (const [step, want] of [[enter(0, 5), ['Alpha', '']], [all(enter(0, 5), type(1, 0, 'X')), ['Alpha', 'X']], [enter(0, 0), ['', 'Alpha']]] as const)
        await room(FOUR, 2, async (cs, hub, src) => {
          await race(cs, first, [list(0), step])
          await same(cs, [...want, 'Beta', 'Gamma', 'End'], hub, src)
          expect(lists(cs[0])).toBe('bullet bullet - - -')
          expect(lists(cs[1])).toBe('bullet bullet - - -')
        })
  })
})

/**
 * Every place of a small document whose characters are all different: a split or a deletion by each of the two, one after
 * the other or at the same moment, then undo and redo by either. (Of all these the tests take one in `every`.)
 */
describe('collab docx: a step of each at any place, then undo and redo', () => {
  /** [x, y) of the text deleted, `|` being the start of a paragraph and `^` a page break, or a split at x */
  type Edit = [x: number, y?: number]
  const TEXT = 'ab|cd|ef|gh'
  const isStart = (c: string) => c === '|' || c === '^'
  const place = (c: Copy, g: number): [number, number] => {
    for (const [i, b] of c.st.blocks.entries()) {
      if (b.t !== 'p') continue
      const n = runsText(b.runs as RRun[]).length
      if (g <= n) return [i, g]
      g -= n + 1
    }
    throw new Error('no such place')
  }
  const edit = (c: Copy, [x, y]: Edit) => (y === undefined ? enter(...place(c, x))(c) : del(...place(c, x), ...place(c, y))(c))
  const textOf = (blocks: Block[]) => said(blocks).filter((t) => t !== '[sect]').join('|').replaceAll('|^', '^')
  const tick = () => new Promise<void>((r) => setImmediate(r))
  const quiet = async (cs: Copy[]) => {
    // (thousands of ticks go by in a few milliseconds: it is time that is up)
    const end = Date.now() + 10_000
    while (Date.now() < end) {
      await tick()
      if (cs.some((c) => c.collab.pending || c.collab.status !== 'live' || c.ed.busy) || new Set(cs.map((c) => c.collab.session.rev)).size > 1) continue
      await Promise.all(cs.map((c) => c.collab.session.idle()))
      if (cs.every((c) => !c.collab.pending)) return
    }
    throw new Error('did not settle')
  }

  /** steps of A (the first ones) and one of B (the last), then an undo or redo by each of `order`; how many were left out */
  async function run(src: Blob, doc: string, mode: 'settled' | 'A first' | 'B first', edits: Edit[], order: number[]) {
    const hub = new CollabHub()
    const cs = [await join(hub, 'A', src), await join(hub, 'B', src)]
    for (const c of cs) c.wire.ms = 0
    await quiet(cs)
    // all there ever was, in order: `by` the split that made it, `gone` the deletions it was in; and the steps in force
    const all: { c: string; by?: number; gone: number[] }[] = [...doc].map((c) => ({ c, gone: [] }))
    const on = edits.map(() => false)
    const there = (but?: number) => all.filter((e) => (e.by === undefined || (on[e.by] && e.by !== but)) && !e.gone.some((w) => on[w] && w !== but))
    const last = edits.length - 1
    /** step `w`, of the text as its author sees it */
    const step = (w: number, seen: typeof all) => {
      const [x, y] = edits[w].map((g) => Math.min(g!, seen.length)) as Edit
      if (x === y) return
      edit(cs[w < last ? 0 : 1], [x, y] as Edit)
      on[w] = true
      if (y === undefined) all.splice(x < seen.length ? all.indexOf(seen[x]) : all.length, 0, { c: '|', by: w, gone: [] })
      else for (const e of seen.slice(x, y)) e.gone.push(w)
    }
    const now = async (what: string) => {
      const texts = cs.map((c) => textOf(c.st.blocks))
      expect([what, texts[1]]).toEqual([what, texts[0]])
      return texts[0]
    }
    const files = async (what: string) => {
      const late = await join(hub, 'C', src)
      late.wire.ms = 0
      await quiet([...cs, late])
      for (const c of [...cs, late]) {
        const again = await load(await c.client.call('save'))
        expect([what, said(c.st.blocks), said(again.st.blocks)]).toEqual([what, said(cs[0].st.blocks), said(cs[0].st.blocks)])
        again.client.destroy()
      }
      late.collab.close()
      late.client.destroy()
      await quiet(cs)
    }
    const what = `${mode} ${JSON.stringify(edits)}`
    const seen = there()
    if (mode === 'B first') step(last, seen)
    for (let w = 0; w < last; w++) step(w, there(last))
    if (mode === 'settled') await quiet(cs)
    if (mode !== 'B first') step(last, mode === 'settled' ? there() : seen)
    await quiet(cs)
    let text = await now(what)
    expect([what, text]).toEqual([what, there().map((e) => e.c).join('')])
    let did = ''
    let left = 0
    const [done, undone] = [[edits.map((_, w) => w).filter((w) => w < last && on[w]), on[last] ? [last] : []], [[], []] as number[][]]
    for (const who of order) {
      const undo = done[who].length > 0
      const w = (undo ? done : undone)[who].pop()
      if (w === undefined) continue
      const was = text
      const { ed } = cs[who]
      const stack = (ed as unknown as { history: object[]; future: object[] })[undo ? 'future' : 'history']
      const had = stack.length
      ed[undo ? 'undo' : 'redo']()
      const out = stack.length === had
      did += ` ${undo ? 'undo' : 'redo'} ${'AB'[who]}`
      on[w] = !undo
      await quiet(cs)
      text = await now(what + did)
      if (doc.includes('^')) await files(what + did)
      const want = there()
      const chars = text.replace(/[|^]/g, '')
      const exact = chars === want.filter((e) => !isStart(e.c)).map((e) => e.c).join('') && text.split(/[|^]/).length === want.filter((e) => isStart(e.c)).length + 1
      if (text === was && (out || !exact)) {
        on[w] = undo
        left++
        continue
      }
      ;(undo ? undone : done)[who].push(w)
      if (mode === 'settled') expect([what + did, `${text} for ${want.map((e) => e.c).join("")}`, exact]).toEqual([what + did, `${text} for ${want.map((e) => e.c).join("")}`, true])
      // (what both deleted comes back with the undo of one: nothing is lost that neither has deleted now, or there twice)
      expect([what + did, chars]).toEqual([what + did, [...doc].filter((c) => !isStart(c) && chars.includes(c)).join('')])
      for (const e of want) if (!isStart(e.c)) expect([what + did, chars]).toEqual([what + did, expect.stringContaining(e.c)])
    }
    await files(what + did)
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
    return left
  }

  const editsOf = (n: number) => {
    const places = Array.from({ length: n + 1 }, (_, i) => i)
    return places.flatMap((x): Edit[] => [[x], ...places.slice(x + 1).map((y): Edit => [x, y])])
  }
  const edits = editsOf(TEXT.length)
  const orders = [0, 1, 2, 3, 4, 5, 6, 7].map((n) => [n & 1, (n >> 1) & 1, n >> 2])
  const modes = ['settled', 'A first', 'B first'] as const
  const SECT = '<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
  for (const [name, sect, of, every] of [
    ['four paragraphs', '', edits, 41],
    // (a deletion of the start of the paragraph with the break, or of the one after it, is not for here: see #141)
    ['a section break after the second', SECT, edits.filter(([x, y]) => y === undefined || ![2, 5].some((g) => x <= g && g < y)), 11],
  ] as const)
    test(name, async () => {
      const src = await bareDocx([...TEXT.split('|')].map((t, i) => para(t, i === 1 ? sect : '')).join(''))
      let n = 0
      for (const a of of) for (const b of of) if (n++ % every === 0) for (const mode of modes) await run(src, TEXT, mode, [a, b], orders[Math.floor(n / every) % 8])
    }, 60_000)

  const CUTS = 'ab|cd^ef|gh'
  for (const [name, steps, every] of [
    ['a page break in the second paragraph', edits.map((a) => [a]), 83],
    ['… and two steps of the one before it is sent', edits.flatMap((a) => editsOf(CUTS.length + (a[1] === undefined ? 1 : a[0] - a[1])).map((then) => [a, then])), 4999],
  ] as const)
    test(name, async () => {
      const src = await bareDocx(para('ab') + CUT('cd', 'ef') + para('gh'))
      let n = 0
      for (const as of steps) for (const b of edits) if (n++ % every === 0) for (const mode of modes) await run(src, CUTS, mode, [...as, b], [...orders[Math.floor(n / every) % 8], 0])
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

  test('which ops deleted some of the same text is told by what they were made of', () => {
    const op = (pid: number, at: number, del: number, t = ''): DocxOp => ({ t: 'text', pid, at, del, ins: t ? line(t) : [] })
    const alike = (ops: DocxOp[], prior: DocxOp[]) => adapter.alike(ops, prior).map((l) => l!.map((x) => prior.indexOf(x)))
    // (the second of each is of the text the first left)
    expect(alike([op(1, 0, 1), op(1, 0, 1)], [op(1, 2, 1), op(1, 1, 1, 'xy'), op(1, 1, 2)])).toEqual([[], [1]])
    expect(alike([op(1, 0, 4)], [op(1, 1, 0, 'x'), op(1, 1, 1)])).toEqual([[]])
    // (in paragraphs that were joined, or split; a join is one of the end of a paragraph)
    const [join, split] = [paras([1, 2], ['ab', 'cd'], [p(1, 'abcd')]), paras([1], ['abcd'], [p(1, 'ab'), p(9, 'cd', 1)])]
    expect(alike([join, op(1, 2, 1)], [op(2, 0, 1), op(2, 0, 1), join])).toEqual([[2], [0]])
    expect(alike([split, op(9, 0, 1)], [op(1, 2, 1), op(1, 0, 1)])).toEqual([[], [0]])
    // (parts a page break cuts are one text)
    const paged = paras([1, 1], ['ab', 'cd'], [p(1, 'ab'), { ...p(1, 'd'), pb: true } as Paragraph])
    expect(alike([paged], [op(1, 3, 1), op(1, 4, 1)])).toEqual([[0]])
    const n = 20_000
    const ids = Array.from({ length: n }, (_, i) => i + 1)
    const many = paras(ids, ids.map(() => 'abcd'), ids.map((i) => p(i, 'ad')))
    const t = performance.now()
    expect(alike([many], [many])).toEqual([[0]])
    // (Replace All in a long paragraph, the last one first, and a change in another paragraph, in the same one, or as many there)
    const every = Array.from({ length: n }, (_, i) => op(1, (n - 1 - i) * 2, 1, 'X'))
    expect(alike([op(2, 0, 1)], every)).toEqual([[]])
    expect(alike([op(1, 5, 4)], every)).toEqual([[n - 5, n - 4]])
    expect(alike(every, [op(1, 5, 4)]).flatMap((l, i) => (l.length ? [i] : []))).toEqual([n - 5, n - 4])
    expect(alike(every, every)).toEqual(every.map((_, i) => [i]))
    expect(performance.now() - t).toBeLessThan(5000)
  })

  test('places no text has, and very many ops: no more than a moment', () => {
    const op = (pid: number, at: number, del: number, t = '', more: object = {}): DocxOp => ({ t: 'text', pid, at, del, ins: t ? line(t) : [], ...more })
    const [far, split] = [Number.MAX_SAFE_INTEGER, paras([1], ['abcd'], [p(1, 'ab'), p(9, 'cd', 1)])]
    const quick = (f: () => void) => {
      const t = performance.now()
      f()
      expect(performance.now() - t).toBeLessThan(4000)
    }
    quick(() => expect(adapter.alike([op(1, 0, far - 1), op(1, 2, 1)], [op(2, 0, 1)])).toEqual([[], []]))
    const places = [0, 1, 3, 2 ** 31, far - 2, far - 1, far]
    quick(() => {
      for (const a of places)
        for (const b of places)
          for (const c of places)
            for (const look of [{}, { look: true }]) {
              const [x, y] = [op(1, a, b, 'xy', look), op(1, c, b)]
              adapter.alike([x, y, split, x], [y, x, y])
              for (const [one, two] of [[x, y], [y, x], [x, split], [split, x]]) for (const seen of [false, true]) adapter.transform(one, two, seen)
            }
    })
    const n = 20_000
    const many = (f: (i: number) => DocxOp) => Array.from({ length: n }, (_, i) => f(i))
    for (const ops of [many((i) => op(1, i, 0, 'a')), many(() => op(1, 0, 1)), many((i) => op(1, i, 1)), many(() => op(1, 0, n, 'a', { look: true })), many((i) => op(i, 0, 2))])
      // (too many to tell: the session says so of each)
      quick(() => {
        try {
          expect(adapter.alike(ops, ops)).toHaveLength(n)
        } catch (e) {
          expect(String(e)).toContain('too many')
        }
      })
    // (a paragraph with very many places replaced, and as many looks)
    const cuts = Array.from({ length: n }, (_, i) => [i * 2, 1, 0])
    const looks = cuts.map((_, i) => ({ t: 'text', text: 'b', s: { b: i % 2 > 0 } }))
    const odd = paras([1], ['ab'.repeat(n)], [{ ...p(1, ''), runs: looks } as unknown as Paragraph], { cuts })
    quick(() => adapter.transform(odd, op(1, 5, 1, 'x')))
    quick(() => adapter.transform(op(1, 5, n, 'x'), odd))
  })

  test('a step that is none is not taken for one, and the editor is told all the same', () => {
    const told: { edit?: Theirs | null; shared: unknown[] }[] = []
    const collab = new DocxCollab(null as never)
    Object.assign(collab, { site: 3, host: { editor: { remoteCuts: (x: typeof told) => told.push(...x) } } })
    const op = (more: object): DocxOp => ({ t: 'text', pid: 1, at: 0, del: 1, ins: [], ...more }) as DocxOp
    const landed = (x: DocxOp, own: DocxOp[] | null) => {
      told.length = 0
      collab.landed([x], [[]], [x], [own])
      return told
    }
    for (const step of [1, 0, {}, [], true, '', '3', '3.x', 'x3.4', null]) {
      const [text] = landed(op({ step, back: 1, was: { pid: 1 } }), [op({ step })])
      expect([step, text]).toEqual([step, { pids: [1], edit: { pid: 1, at: 0, del: 1, ins: [] }, shared: [undefined] } as never])
      const [changed] = landed(paras([1], ['ab'], [p(1, 'b')], { step }), [])
      expect([step, 'step' in (changed.edit ?? { step })]).toEqual([step, false])
    }
    expect(landed(op({ step: '4.7', back: true }), [op({ step: '3.5' }), op({ step: '4.6' })])[0]).toMatchObject({ edit: { step: '4.7', back: true }, shared: [5] })
    expect(landed(op({}), null)[0].shared).toEqual([undefined])
  })

  test('the order the keys of a look were set in is no other look', () => {
    const [a, b] = [{ b: true, color: 'red' }, { color: 'red', b: true }].map((s) => ({ ...p(1, ''), runs: [{ t: 'text', text: 'ab', s }] }) as unknown as Paragraph)
    expect(relooked([a], [b], [])).toBe(false)
    expect(relooked([a], [p(1, 'ab')], [])).toBe(true)
  })

  test('ops of an odd shape are no reason to stop', () => {
    const good = paras([1, 2], ['Alpha', 'Beta'], [p(1, 'AlphaBeta')])
    for (const odd of [paras([1, 2], ['Alpha'], [p(1, 'x')]), paras([1], ['Alpha'], []), paras([1, 2], [1, 2] as never, [p(1, 'x')]), paras([1, 3], ['Alpha', 'Beta'], [p(1, 'x')]), paras([1], ['other'], [p(1, 'x')])]) {
      expect(() => adapter.transform(good, odd)).not.toThrow()
      expect(() => adapter.transform(odd, good)).not.toThrow()
    }
  })

  test('an odd op, after a step here or at the same moment: its undo and what comes later go on', async () => {
    const log = console.error
    console.error = () => {}
    const run = (r: unknown) => [{ t: 'p', pid: 1, ps: {}, runs: [r] }]
    const tbl = (blocks: unknown[]) => [{ t: 'tbl', tid: 1, rows: [{ cells: [{ blocks }] }] }]
    const odd: ({ t: string } & Record<string, unknown>)[] = [
      { t: 'paras', before: [1], base: {}, next: null },
      { t: 'paras', before: [1], base: ['Aeta'], next: run(null) },
      { t: 'paras', before: [1], base: ['Aeta'], next: run({ t: 'text' }) },
      { t: 'paras', before: null, next: run({ t: 'text', text: 'x' }) },
      { t: 'text', pid: 1, at: 1, del: 1 },
      { t: 'text', pid: 1, at: 1, del: 0, ins: [null] },
      { t: 'text', pid: 1, at: 1, del: 0, ins: [{ t: 'text' }] },
      { t: 'text', pid: 1, at: 'x', del: 1, ins: [{ t: 'text', text: 'X' }] },
      { t: 'blocks', before: [], next: [null] },
      { t: 'blocks', before: [], next: tbl([null]) },
      { t: 'blocks', before: [], next: tbl(tbl([null])) },
      { t: 'blocks', before: [], next: tbl([{ t: 'p', pid: 9, ps: {}, runs: [null] }]) },
      { t: 'blocks', before: [], prev: 'x', next: [] },
      { t: 'paras', before: [1], base: ['Aeta'], next: [{ t: 'p', pid: 1, ps: {}, runs: [], orig: 5 }] },
      { t: 'paras', before: [1], base: ['Aeta'], next: [{ t: 'p', pid: 1, runs: [] }] },
      { t: 'paras', before: [1], base: ['Aeta'], next: run({ t: 'box', w: 1, h: 1, blocks: [null] }) },
    ]
    try {
      for (const op of odd)
        for (const later of [true, false])
          await room(FOUR, 2, async (cs) => {
            del(0, 1, 1, 1)(cs[0])
            if (later) await settle(cs)
            // (sent by B, whose editor does not know of it)
            const { transport } = cs[1].collab.session as unknown as { transport: MemoryTransport }
            const send = transport.send.bind(transport)
            transport.send = (m) => send(m.t === 'ops' ? { ...m, ops: [op, ...m.ops] } : m)
            type(later ? 1 : 2, 0, 'Z')(cs[1])
            await settle(cs)
            transport.send = send
            expect([op, said(cs[0].st.blocks)]).toEqual([op, ['Aeta', 'ZGamma', 'End']])
            cs[0].ed.undo()
            await settle(cs)
            expect([op, said(cs[0].st.blocks)]).toEqual([op, ['Alpha', 'Beta', 'ZGamma', 'End']])
            type(0, 0, 'Y')(cs[0])
            await settle(cs)
            expect(said(cs[0].st.blocks)[0]).toStartWith('YA')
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
