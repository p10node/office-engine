/**
 * Joins of paragraphs made at the same time, undone and redone by each editor (#143): no two paragraphs of one id, the
 * files hold what the editors show, and every copy holds the same document. Undo of a join parts what it joined, whatever
 * the other did in these paragraphs since: what the other took out stays away, what they put in stays (#477).
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { idsTwice } from './collab-fuzz-docx'
import { bareDocx, para, table } from './docx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

/** `lag`: ms the engine takes to answer an edit, as a worker does */
async function load(src: Blob, lag = 0) {
  const client = await DocumentClient.open(src, { worker: false })
  if (lag) {
    const direct = client.direct.bind(client) as (m: string, ...a: unknown[]) => Promise<unknown>
    client.direct = ((m: string, ...a: unknown[]) => direct(m, ...a).then(async (r) => (m === 'docx.edit' ? (await sleep(lag), r) : r))) as typeof client.direct
  }
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}

/** `wire.ms`: how long a message takes */
async function join(hub: CollabHub, name: string, src: Blob, lag = 0) {
  const x = await load(src, lag)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const wire = { ms: 1 }
  const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => wire.ms), room: 'd', user: { name } })
  return { ...x, name, wire, collab }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(cs: Copy[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(3)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** the blocks as text: `^` before the part after a page break, a table in brackets */
const said = (blocks: Block[]): string[] =>
  blocks.map((b) => (b.t === 'p' ? (b.pb ? '^' : '') + runsText(b.runs as RRun[]) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => said(c.blocks).join('/')).join('|')).join(';')}]` : '§'))

const xmlOf = async (file: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(file))).bytes('word/document.xml'))

/** every copy shows `want`, saves it (twice alike), has no id twice, and all have one fingerprint */
async function same(cs: Copy[], want: string[]) {
  const files: string[] = []
  for (const c of cs) {
    expect(said(c.st.blocks)).toEqual(want)
    expect(idsTwice(c.st.blocks)).toEqual([])
    const first = await c.client.call('save')
    const again = await load(first)
    expect(said(again.st.blocks)).toEqual(want)
    again.client.destroy()
    files.push(await xmlOf(first))
    expect(await xmlOf(await c.client.call('save'))).toBe(files[files.length - 1])
  }
  expect(new Set(files).size).toBe(1)
  expect(new Set(cs.map((c) => JSON.stringify(c.st.blocks.map((b) => (b.t === 'p' ? b.pid : b.t))))).size).toBe(1)
  expect(new Set(await Promise.all(cs.map((c) => c.client.call('collab.digest')))).size).toBe(1)
}

const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
const FOUR = ['Alpha', 'Beta', 'Gamma', 'End'].map((t) => para(t)).join('')

const line = (t: string) => [{ t: 'text', text: t } as unknown as RRun]
const CUT = (a: string, b: string) => `<w:p><w:r><w:t>${a}</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>${b}</w:t></w:r></w:p>`

/** two editors on `body`, settled */
async function pair(body: string, run: (a: Copy, b: Copy, hub: CollabHub, src: Blob) => Promise<void>, lag = 0) {
  const hub = new CollabHub()
  const src = await bareDocx(body)
  const cs = [await join(hub, 'Ann', src, lag), await join(hub, 'Bob', src, lag)]
  await settle(cs)
  try {
    await run(cs[0], cs[1], hub, src)
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}
/** three on `FOUR`, settled */
async function trio(run: (a: Copy, b: Copy, c: Copy) => Promise<void>) {
  const hub = new CollabHub()
  const src = await bareDocx(FOUR)
  const cs = [await join(hub, 'Ann', src), await join(hub, 'Bob', src), await join(hub, 'Cy', src)]
  await settle(cs)
  try {
    await run(cs[0], cs[1], cs[2])
  } finally {
    for (const c of cs) {
      c.collab.close()
      c.client.destroy()
    }
  }
}
const plenOf = (c: Copy, i: number) => said(c.st.blocks)[i].length
/** what each does before it hears of the other; the hub has Ann's first */
async function race(a: Copy, b: Copy, ann: () => void, bob: () => void) {
  b.wire.ms = 20
  ann()
  bob()
  await settle([a, b])
  b.wire.ms = 1
}
/** steps of the plan one after the other: `a` / `b` undo by Ann / Bob, `A` / `B` redo */
async function follow(a: Copy, b: Copy, plan: string) {
  for (const s of plan) {
    const { ed } = s.toLowerCase() === 'a' ? a : b
    if (s === s.toLowerCase()) ed.undo()
    else ed.redo()
    await settle([a, b])
  }
}

describe('collab docx: joins made at the same time, undone', () => {
  for (const lag of [0, 8])
    test(`the paragraph both joined is there once, an Enter in it and the text after it are in the files${lag ? ' (a slow engine)' : ''}`, async () => {
      await pair(FOUR, async (a, b) => {
        await race(a, b, () => opDelete(a.ed, at(0, 1, 1, 1)), () => opDelete(b.ed, at(1, 1, 2, 1)))
        await same([a, b], ['Aamma', 'End'])
        a.ed.undo()
        // (the copy that undoes: the id was there twice before anything was sent)
        expect(idsTwice(a.st.blocks)).toEqual([])
        await settle([a, b])
        await same([a, b], ['Alpha', 'Bamma', 'End'])
        opEnter(a.ed, at(0, 1))
        opInsert(b.ed, at(1, 3), '!')
        await settle([a, b])
        await same([a, b], ['A', 'lpha', 'Bam!ma', 'End'])
      }, lag)
    })

  // (the document with both joins, with Bob's alone, with Ann's alone)
  const kinds: [string, (a: Copy) => void, (b: Copy) => void, string[], string[], string[]][] = [
    ['Backspace', (a) => opBackspace(a.ed, at(1, 0)), (b) => opBackspace(b.ed, at(2, 0)), ['AlphaBetaGamma', 'End'], ['Alpha', 'BetaGamma', 'End'], ['AlphaBeta', 'Gamma', 'End']],
    ['Delete', (a) => opDeleteForward(a.ed, at(0, 5)), (b) => opDeleteForward(b.ed, at(1, 4)), ['AlphaBetaGamma', 'End'], ['Alpha', 'BetaGamma', 'End'], ['AlphaBeta', 'Gamma', 'End']],
    ['a selection deleted', (a) => opDelete(a.ed, at(0, 1, 1, 1)), (b) => opDelete(b.ed, at(1, 1, 2, 1)), ['Aamma', 'End'], ['Alpha', 'Bamma', 'End'], ['Aeta', 'Gamma', 'End']],
    ['a selection over three deleted', (a) => opDelete(a.ed, at(0, 1, 1, 1)), (b) => opDelete(b.ed, at(1, 1, 3, 1)), ['And'], ['Alpha', 'Bnd'], ['Aeta', 'Gamma', 'End']],
  ]
  for (const [name, ann, bob, both, his, hers] of kinds)
    test(`${name}: undo and redo by one, or by both, of their join alone`, async () => {
      for (const plan of ['aAab', 'abAB', 'baBA'])
        await pair(FOUR, async (a, b) => {
          await race(a, b, () => ann(a), () => bob(b))
          await same([a, b], both)
          const stands = { a: true, b: true }
          for (const step of plan) {
            await follow(a, b, step)
            stands[step.toLowerCase() as 'a' | 'b'] = step !== step.toLowerCase()
            await same([a, b], stands.a ? (stands.b ? both : hers) : stands.b ? his : ['Alpha', 'Beta', 'Gamma', 'End'])
          }
        })
    }, 30_000)

  test('undone by both at the same moment: nothing twice, nothing missing', async () => {
    for (const [, ann, bob] of kinds)
      await pair(FOUR, async (a, b) => {
        await race(a, b, () => ann(a), () => bob(b))
        a.ed.undo()
        b.ed.undo()
        await settle([a, b])
        await same([a, b], ['Alpha', 'Beta', 'Gamma', 'End'])
      })
  })

  test('typed in the paragraph before the join: the text is in the document once after the undo', async () => {
    await pair(FOUR, async (a, b) => {
      const ann = () => {
        opInsert(a.ed, at(1, 1), 'X')
        opBackspace(a.ed, at(1, 0))
      }
      await race(a, b, ann, () => opBackspace(b.ed, at(2, 0)))
      await follow(a, b, 'a')
      await same([a, b], ['Alpha', 'BXetaGamma', 'End'])
      await follow(a, b, 'a')
      await same([a, b], ['Alpha', 'BetaGamma', 'End'])
    })
  })

  test('Enter in the paragraph before the join: the copies stay the same (one lost the other join)', async () => {
    await pair(FOUR, async (a, b) => {
      const ann = () => {
        opEnter(a.ed, at(1, 1))
        opBackspace(a.ed, at(1, 0))
      }
      await race(a, b, ann, () => opDelete(b.ed, at(1, 1, 2, 1)))
      for (const [step, start] of [['', ['AlphaB', 'amma']], ['a', ['Alpha', 'B', 'amma']], ['A', ['AlphaB', 'amma']], ['aa', ['Alpha', 'Bamma']]] as const) {
        await follow(a, b, step)
        await same([a, b], [...start, 'End'])
      }
    })
  })

  test('lines pasted in the paragraph before the join, which the other never saw: they stay, typing in them is undone', async () => {
    await pair(FOUR, async (a, b) => {
      const ann = () => {
        opInsertRuns(a.ed, at(1, 2), [line('one'), line('two')])
        opBackspace(a.ed, at(1, 0))
      }
      await race(a, b, ann, () => opDelete(b.ed, at(1, 1, 2, 1)))
      await follow(a, b, 'a')
      const both = ['Alpha', 'Bone', 'twoamma', 'End']
      await same([a, b], both)
      opInsert(a.ed, at(1, 1), 'NEW')
      await settle([a, b])
      opInsert(b.ed, at(0, 0), '>')
      await settle([a, b])
      await same([a, b], ['>Alpha', 'BNEWone', 'twoamma', 'End'])
      await follow(a, b, 'ab')
      await same([a, b], both)
      await follow(a, b, 'a')
      await same([a, b], ['Alpha', 'Bamma', 'End'])
    })
  })

  // (`m` stands in Gamma too: that the characters are in the document says nothing about the text that was pasted)
  for (const text of ['one', 'm', 'amma'])
    test(`"${text}" and a line pasted at the end of the paragraph before the join: both are there, also after undo and redo`, async () => {
      await pair(FOUR, async (a, b) => {
        const ann = () => {
          opInsertRuns(a.ed, at(1, 4), [line(text), line('two')])
          opBackspace(a.ed, at(1, 0))
        }
        await race(a, b, ann, () => opDelete(b.ed, at(1, 1, 2, 1)))
        for (const step of ['', 'a', 'A', 'a']) {
          await follow(a, b, step)
          await same([a, b], [...(step === 'a' ? ['Alpha', `B${text}`] : [`AlphaB${text}`]), 'twoamma', 'End'])
        }
        await follow(a, b, 'a')
        await same([a, b], ['Alpha', 'Bamma', 'End'])
      })
    })

  // (what the texts show of a change fits more than one place, or less than was replaced: which of two equal texts is the
  // one that was there cannot be told from them)
  // (last: once the step before the join is undone too; the "ta" deleted then, the other deleted as well)
  const alike: [string, (a: Copy) => void, string[]][] = [
    ['pasted before the same text', (a) => opInsertRuns(a.ed, at(1, 2), [line('ta'), line('two')]), ['Bamma']],
    ['pasted over the same text', (a) => opInsertRuns(a.ed, at(1, 2, 1, 4), [line('ta'), line('two')]), ['Bamma']],
    ['pasted after the same text, which is deleted then', (a) => {
      opInsertRuns(a.ed, at(1, 4), [line('ta'), line('two')])
      opDelete(a.ed, at(1, 2, 1, 4))
    }, ['Bta', 'twoamma']],
  ]
  for (const [name, ann, text] of alike)
    test(`"ta" ${name}: it is there with both joins, also after undo and redo`, async () => {
      await pair(FOUR, async (a, b) => {
        await race(a, b, () => (ann(a), opBackspace(a.ed, at(1, 0))), () => opDelete(b.ed, at(1, 1, 2, 1)))
        for (const step of ['', 'a', 'A', 'a']) {
          await follow(a, b, step)
          await same([a, b], [...(step === 'a' ? ['Alpha', 'Bta'] : ['AlphaBta']), 'twoamma', 'End'])
        }
        await follow(a, b, 'a')
        await same([a, b], ['Alpha', ...text, 'End'])
      })
    })

  test('typed text undone after the join: the same characters in the paragraph the other joined stay', async () => {
    await pair(FOUR, async (a, b) => {
      const ann = () => {
        opInsertRuns(a.ed, at(1, 0), [line('x'), line('two')])
        opInsert(a.ed, at(1, 1), 'amma')
        opBackspace(a.ed, at(1, 0))
      }
      await race(a, b, ann, () => opDelete(b.ed, at(1, 0, 2, 0)))
      for (const text of [['xamma', 'twoGamma'], ['x', 'twoGamma'], ['Gamma']]) {
        await follow(a, b, 'a')
        await same([a, b], ['Alpha', ...text, 'End'])
      }
    })
  })

  // (the second: what the other's join says it found in the paragraph is what stands there, and is not that)
  for (const [o, text, first, after, left] of [[4, 'm', 'Betam', 'two', 'Bm'], [2, 'ta', 'Beta', 'twota', 'Bta']] as const)
    test(`"${text}" and a line pasted at ${o} before the join, the other join on its way behind an edit of theirs: they are not lost`, async () => {
      await pair(FOUR, async (a, b) => {
        // Bob's join waits for his typing to come back: when it is sent it says it was made after Ann's paste, which it was not
        b.wire.ms = 40
        opInsert(b.ed, at(3, 3), '?')
        await sleep(5)
        opDelete(b.ed, at(1, 1, 2, 1))
        opInsertRuns(a.ed, at(1, o), [line(text), line('two')])
        await sleep(60)
        expect(said(a.st.blocks)).toEqual(['Alpha', first, after, 'Gamma', 'End?'])
        opBackspace(a.ed, at(1, 0))
        await settle([a, b])
        b.wire.ms = 1
        for (const step of ['', 'a']) {
          await follow(a, b, step)
          await same([a, b], [...(step ? ['Alpha', left] : ['Alpha' + left]), 'twoamma', 'End?'])
        }
      })
    })

  describe('a paragraph the other joined and brought back holds what was typed in it: undo and redo of the typing go on', () => {
    const X = (c: Copy) => opInsert(c.ed, at(1, 2), 'X')
    // [name, what comes before Bob's join, and while he undoes it; the paragraph without and with the X]
    const ways: [string, ((a: Copy, b: Copy, c: Copy) => void) | undefined, ((a: Copy, b: Copy, c: Copy) => void) | undefined, string, string][] = [
      ['nothing else', undefined, undefined, 'Beta', 'BeXta'],
      ['a third one typed in it before', (_a, _b, c) => opInsert(c.ed, at(1, plenOf(c, 1)), 'cy'), undefined, 'Betacy', 'BeXtacy'],
      ['the other typed in it before', (_a, b) => opInsert(b.ed, at(1, 0), 'X'), undefined, 'XBeta', 'XBeXta'],
      ['the third one types elsewhere while the other undoes', undefined, (_a, _b, c) => opInsert(c.ed, at(2, 0), '?'), 'Beta', 'BeXta'],
    ]
    for (const [name, before, during, without, withX] of ways)
      for (const step of ['undo', 'redo'] as const)
        test(`${step}, ${name}`, async () => {
          await trio(async (a, b, c) => {
            const all = [a, b, c]
            X(a)
            await settle(all)
            if (step === 'redo') {
              a.ed.undo()
              await settle(all)
            }
            before?.(a, b, c)
            await settle(all)
            opBackspace(b.ed, at(1, 0))
            await settle(all)
            b.wire.ms = during ? 15 : 1
            b.ed.undo()
            during?.(a, b, c)
            await settle(all)
            const rest = ['Gamma', during ? '?End' : 'End']
            await same(all, ['Alpha', step === 'undo' ? withX : without, ...rest])
            for (const x of step === 'undo' ? (['undo', 'redo', 'undo'] as const) : (['redo', 'undo', 'redo'] as const)) {
              a.ed[x]()
              await settle(all)
              await same(all, ['Alpha', x === 'undo' ? without : withX, ...rest])
            }
          })
        })

    test('they brought back an older one, without it: the undo does not take the same characters of another', async () => {
      await pair(para('Alpha') + table([['t']]) + para('Beta') + para('Gamma') + para('End'), async (a, b) => {
        const s = at(0, 5, 2, 4)
        const bob = () => {
          b.ed.deleteAcross(s.a, s.f)
          b.ed.undo()
        }
        await race(a, b, () => opInsert(a.ed, at(2, 2), 'X'), bob)
        const there = () => said(a.st.blocks).filter((t) => t.startsWith('Be'))
        expect(there()).toEqual(['Beta'])
        opInsert(b.ed, at(said(b.st.blocks).indexOf('Beta'), 2), 'X')
        await settle([a, b])
        // (hers came to the place the text was deleted at)
        const now = ['AlphaX', '[t]', 'BeXta', 'Gamma', 'End']
        await same([a, b], now)
        await follow(a, b, 'a')
        await same([a, b], ['Alpha', ...now.slice(1)])
      })
    })
  })

  test('the other join took nothing of the text of the paragraph: undo and redo of the one alone', async () => {
    await pair(FOUR, async (a, b) => {
      await race(a, b, () => opBackspace(a.ed, at(1, 0)), () => opDelete(b.ed, at(1, 4, 2, 5)))
      for (const step of ['', 'a', 'A']) {
        await follow(a, b, step)
        await same([a, b], [...(step === 'a' ? ['Alpha', 'Beta'] : ['AlphaBeta']), 'End'])
      }
    })
  })

  test('a deletion across a table, undone and redone: the other join stays in the document', async () => {
    const doc = para('Alpha') + table([['t']]) + para('Beta') + para('Gamma') + para('End')
    const s = at(0, 1, 2, 1)
    await pair(doc, async (a, b) => {
      await race(b, a, () => opDelete(b.ed, at(2, 1, 3, 1)), () => void a.ed.deleteAcross(s.a, s.f))
      for (const [step, want] of [['', ['Aamma', 'End']], ['a', ['Alpha', '[t]', 'Bamma', 'End']], ['A', ['Aamma', 'End']]] as const) {
        await follow(a, b, step)
        await same([a, b], [...want])
      }
    })
    // (in this order the merge puts the paragraph with the other join back below: the step would bring it in twice, so it
    // is left out)
    await pair(doc, async (a, b) => {
      await race(a, b, () => void a.ed.deleteAcross(s.a, s.f), () => opDelete(b.ed, at(2, 1, 3, 1)))
      const both = ['Aamma', 'End']
      await same([a, b], both)
      await follow(a, b, 'a')
      await same([a, b], ['Alpha', '[t]', 'Bamma', 'End'])
      await follow(a, b, 'A')
      await same([a, b], both)
    })
  })

  test('a table put in, the paragraph before it split by the other: undo finds nothing to take away, redo puts nothing in twice', async () => {
    await pair(FOUR, async (a, b) => {
      a.ed.input.lastSel = at(3, 3)
      a.ed.insertTable(1, 1)
      await settle([a, b])
      expect(said(a.st.blocks)).toEqual(['Alpha', 'Beta', 'Gamma', 'End', '[]', ''])
      opEnter(b.ed, at(3, 1))
      await settle([a, b])
      await follow(a, b, 'aA')
      await same([a, b], ['Alpha', 'Beta', 'Gamma', 'E', 'nd', '[]', ''])
    })
  })

  test('a bookmark and a comment in the paragraph both joined: each is in the files once', async () => {
    const beta = '<w:p><w:r><w:t>Be</w:t></w:r><w:bookmarkStart w:id="7" w:name="mark"/><w:r><w:t>ta</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>'
    await pair(para('Alpha') + beta + para('Gamma') + para('End'), async (a, b) => {
      const range = a.ed.commentRange(at(1, 0, 1, 4))!
      void a.client.call('comments.set', 'A0000001', { id: 'A0000001', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'note' })
      a.ed.markComment('A0000001', range)
      await settle([a, b])
      await race(a, b, () => opBackspace(a.ed, at(1, 0)), () => opBackspace(b.ed, at(2, 0)))
      for (const plan of ['', 'a', 'b']) {
        await follow(a, b, plan)
        await same([a, b], [...(plan === '' ? ['AlphaBetaGamma'] : plan === 'a' ? ['Alpha', 'BetaGamma'] : ['Alpha', 'Beta', 'Gamma']), 'End'])
        const xml = await xmlOf(await a.client.call('save'))
        for (const mark of ['<w:bookmarkStart ', '<w:bookmarkEnd ', '<w:commentRangeStart ', '<w:commentRangeEnd ']) expect(xml.split(mark).length - 1).toBe(1)
        expect(a.ed.commentPlaces().get('A0000001')?.quote).toBe('Beta')
      }
    })
  })

  test('a paragraph a page break cuts, joined by both: its parts stay together', async () => {
    await pair(para('Alpha') + CUT('Pre', 'Post') + para('Gamma') + para('End'), async (a, b) => {
      await race(a, b, () => opBackspace(a.ed, at(1, 0)), () => opBackspace(b.ed, at(3, 0)))
      for (const plan of ['', 'a', 'b']) {
        await follow(a, b, plan)
        await same([a, b], [...(plan ? ['Alpha', 'Pre'] : ['AlphaPre']), ...(plan === 'b' ? ['^Post', 'Gamma'] : ['^PostGamma']), 'End'])
      }
    })
  })

  test('a paragraph a page break cuts, its first part joined: redo does not take away what the other typed since', async () => {
    await pair(para('Alpha') + CUT('Be', 'ta') + para('Gamma') + para('End'), async (a, b) => {
      await race(a, b, () => opBackspace(a.ed, at(1, 0)), () => opBackspace(b.ed, at(3, 0)))
      for (const step of ['', 'a', 'A', 'a']) {
        await follow(a, b, step)
        await same([a, b], [...(step === 'a' ? ['Alpha', 'Be'] : ['AlphaBe']), '^taGamma', 'End'])
      }
      opInsert(b.ed, at(2, 7), '!')
      await settle([a, b])
      await follow(a, b, 'A')
      await same([a, b], ['AlphaBe', '^taGamma!', 'End'])
    })
  })

  test('Enter undone while the other joins the new paragraph with the next: the redo parts the text there, once', async () => {
    await pair(FOUR, async (a, b) => {
      opEnter(a.ed, at(1, 2))
      await settle([a, b])
      await race(a, b, () => a.ed.undo(), () => opBackspace(b.ed, at(3, 0)))
      for (const step of ['', 'A', 'a']) {
        await follow(a, b, step)
        await same([a, b], ['Alpha', ...(step === 'A' ? ['Be', 'taGamma'] : ['BetaGamma']), 'End'])
      }
    })
  })

  test('three editors, each a join on: every order of undo leaves the copies the same, and one who joins later from a snapshot has that document', async () => {
    for (const plan of ['012', '021', '102', '120', '201', '210']) {
      const hub = new CollabHub()
      const src = await bareDocx(['Alpha', 'Beta', 'Gamma', 'Delta', 'End'].map((t) => para(t)).join(''))
      const cs = [await join(hub, 'Ann', src), await join(hub, 'Bob', src), await join(hub, 'Cy', src)]
      await settle(cs)
      cs.forEach((c, i) => (c.wire.ms = 1 + i * 15))
      cs.forEach((c, i) => opBackspace(c.ed, at(i + 1, 0)))
      await settle(cs)
      for (const c of cs) c.wire.ms = 1
      await same(cs, ['AlphaBetaGammaDelta', 'End'])
      const text = ['Alpha', 'Beta', 'Gamma', 'Delta', 'End']
      const apart = [true, false, false, false, true]
      for (const i of plan) {
        cs[Number(i)].ed.undo()
        await settle(cs)
        apart[Number(i) + 1] = true
        await same(cs, text.reduce<string[]>((now, t, k) => (apart[k] ? [...now, t] : [...now.slice(0, -1), now[now.length - 1] + t]), []))
      }
      // the room as a snapshot, on a fresh copy of the upload
      const taken = await DocumentClient.open(src, { worker: false })
      const snap = await compact(taken, { batches: hub.rooms.get('d')!.log })
      const late = await DocumentClient.open(src, { worker: false })
      await compact(late, { from: decode<Snapshot>(encode(snap)), batches: [] })
      expect(await late.call('collab.digest')).toBe((await cs[0].client.call('collab.digest'))!)
      const file = await load(await late.call('save'))
      expect(said(file.st.blocks)).toEqual(text)
      for (const c of cs) c.collab.close()
      for (const c of [...cs.map((x) => x.client), taken, late, file.client]) c.destroy()
    }
  }, 30_000)
})

describe('collab docx: what undo keeps of the edits of others', () => {
  type Inside = { joinedTo: Map<number, unknown>; back: Map<number, unknown>; remoteAt: Map<number, unknown>; sentAt: Map<number, unknown>; stands: Map<number, unknown>; locate: (pid: number) => unknown }

  test('Enter and Backspace over and over by the other: nothing is kept for paragraphs no step here has, nothing at all without steps', async () => {
    await pair(FOUR, async (a, b) => {
      const kept = a.ed as unknown as Inside
      const often = async () => {
        for (let i = 0; i < 40; i++) {
          opEnter(b.ed, at(1, 2))
          opBackspace(b.ed, at(2, 0))
        }
        await settle([a, b])
      }
      await often()
      expect([kept.joinedTo.size, kept.back.size, kept.remoteAt.size, kept.sentAt.size, kept.stands.size]).toEqual([0, 0, 0, 0, 0])
      opInsert(a.ed, at(0, 5), '!')
      await often()
      expect([kept.joinedTo.size, kept.back.size]).toEqual([0, 0])
      // what a step needs is there, and goes with the step
      await race(a, b, () => opBackspace(a.ed, at(1, 0)), () => opBackspace(b.ed, at(2, 0)))
      expect([...kept.sentAt.keys()]).toContain(2)
      await follow(a, b, 'aa')
      await same([a, b], ['Alpha', 'BetaGamma', 'End'])
      b.collab.close()
      a.collab.close()
      for (let i = 0; i < 510; i++) opEnter(a.ed, at(0, 1))
      expect([kept.joinedTo.size, kept.back.size, kept.remoteAt.size, kept.sentAt.size, kept.stands.size]).toEqual([0, 0, 0, 0, 0])
    })
  })

  test('a deletion of many paragraphs, undone and redone: the document is not looked through for each of them', async () => {
    await pair(Array.from({ length: 700 }, (_, i) => para(`P${i}`)).join(''), async (a, b) => {
      await race(a, b, () => opDelete(a.ed, at(10, 1, 600, 1)), () => opBackspace(b.ed, at(601, 0)))
      const was = said(a.st.blocks)
      expect(idsTwice(a.st.blocks)).toEqual([])
      const ed = a.ed as unknown as Inside
      const locate = ed.locate.bind(a.ed)
      let looks = 0
      ed.locate = (pid) => (looks++, locate(pid))
      a.ed.undo()
      a.ed.redo()
      expect(looks).toBeLessThan(20)
      ed.locate = locate
      await settle([a, b])
      await same([a, b], was)
    })
  })
})

describe('docx: undo in a paragraph a page break cuts', () => {
  const alone = async (step: (e: Awaited<ReturnType<typeof load>>) => void, after: string[]) => {
    const x = await load(await bareDocx(para('Alpha') + CUT('Pre', 'Post') + para('Gamma')))
    const saved = async () => {
      while (x.ed.busy) await sleep(1)
      const r = await load(await x.client.call('save'))
      r.client.destroy()
      return said(r.st.blocks)
    }
    const was = said(x.st.blocks)
    step(x)
    expect(said(x.st.blocks)).toEqual(after)
    for (let i = 0; i < 2; i++) {
      x.ed.undo()
      expect(said(x.st.blocks)).toEqual(was)
      expect(idsTwice(x.st.blocks)).toEqual([])
      expect(await saved()).toEqual(was)
      x.ed.redo()
      expect(said(x.st.blocks)).toEqual(after)
      expect(await saved()).toEqual(after)
    }
    x.client.destroy()
  }

  test('typing after the break: the part before it stays (it was written over)', () => alone((x) => opInsert(x.ed, at(2, 1), '!'), ['Alpha', 'Pre', '^P!ost', 'Gamma']))
  test('the paragraph after it joined to its last part: that paragraph comes back, with its id alone', () => alone((x) => opBackspace(x.ed, at(3, 0)), ['Alpha', 'Pre', '^PostGamma']))
})
