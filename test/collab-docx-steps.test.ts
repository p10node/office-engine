/**
 * What the ops of a shared DOCX say of the steps they are (#477): each has a name, the step of the history knows it, and it
 * says what its author had seen and where in that it took out and put in something.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { DocxCollab, type DocxOp } from '../src/collab/docx'
import { sawAt, tracedBy } from '../src/collab/docx-trace'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

type Text = Extract<DocxOp, { t: 'text' }>
const splice = (id: string, at: number, del: number, ins = ''): Text => ({ t: 'text', pid: 1, id, at, del, ins: ins ? ([{ t: 'text', text: ins }] as Inline[]) : [] })
const over = (op: DocxOp, prior: DocxOp) => new DocxCollab({} as DocumentClient).transform(op, prior) as Text

describe('collab docx: what an op says of what its author had seen', () => {
  const line = (pid: number, t: string) => ({ t: 'p', pid, ps: {}, runs: t ? [{ t: 'text', text: t }] : [] }) as Paragraph
  const cell = { t: 'tbl', tid: 9, item: 4, rows: [] } as unknown as Block

  test('where it took text out and put some in, paragraph by paragraph', () => {
    const said = (op: DocxOp, before: Block[], next: Block[]) => sawAt(op, { before, next }, 3)?.at
    expect(said(splice('B', 1, 2, 'x'), [line(1, 'abcd')], [line(1, 'axd')])).toEqual([['¶1', 0, 0], ['¶1', 1, 2]])
    // (at the start: after the paragraph's start)
    expect(said(splice('B', 0, 0, 'x'), [line(1, 'ab')], [line(1, 'xab')])).toEqual([['¶1', -1, 0]])
    const op: DocxOp = { t: 'blocks', before: [{ p: 1 }, { tid: 9, item: 4 }, { p: 3 }], prev: null, next: [line(1, 'ad')], moved: [[1, 0, 1, 1, 0], [3, 1, 2, 1, 1]] }
    expect(said(op, [line(1, 'ab'), cell, line(3, 'cd')], [line(1, 'ad')])).toEqual([['¶1', 1, 1], ['T4', -1, 1], ['¶3', -1, 2]])
  })

  test('whatever it is moved past, also when nothing of it is left: that stays, with its name', () => {
    const saw = { rev: 3, at: [['¶1', 1, 2]] as [string, number, number][] }
    const b = { ...splice('B', 1, 2), saw }
    const enter: DocxOp = { t: 'paras', before: [1], base: ['abcd'], next: [line(1, 'ab'), line(7, 'cd')] }
    for (const prior of [splice('A', 0, 4), splice('A', 2, 0, 'x'), enter, { ...splice('', 0, 1), id: undefined }]) expect(over(over(b, prior), splice('C', 0, 1))).toMatchObject({ id: 'B', saw })
    // (an op of an older editor says nothing, and is given nothing)
    expect(over({ ...splice('', 1, 2), id: undefined }, splice('A', 0, 4))).not.toHaveProperty('saw')
  })

  test('what a peer says that makes no sense is as if it was not said', () => {
    const at = Array(1000).fill(['¶1', 0, 1])
    expect(tracedBy({ ...splice('B', 1, 2), saw: { rev: 1, at } }).saw?.at).toHaveLength(1000)
    for (const saw of [7, {}, { rev: 1, at: [...at, at[0]] }, { rev: -1, at: [] }, { rev: 1, at: [[]] }, { rev: 1, at: [['¶1', -2, 1]] }, { rev: 1, at: [['¶1', 0, NaN]] }]) expect(tracedBy({ ...splice('B', 1, 2), saw } as unknown as DocxOp).saw).toBeUndefined()
    for (const odd of [7, 'x']) expect(over(splice('B', 1, 2), odd as unknown as DocxOp)).toEqual(splice('B', 1, 2))
  })
})

async function open(src: Blob, hub: CollabHub) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor: ed, st })
  return { client, st, ed, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name: 'A' } }) }
}
const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
type Step = { ids?: string[] }

describe('collab docx: the ops a step of the history was made by', () => {
  const pair = async (body: string, run: (a: Awaited<ReturnType<typeof open>>, b: Awaited<ReturnType<typeof open>>, quiet: () => Promise<void>) => Promise<void>) => {
    const [src, hub] = [await bareDocx(body), new CollabHub()]
    const cs = [await open(src, hub), await open(src, hub)]
    const quiet = async () => {
      for (let i = 0; i < 2000; i++) {
        await new Promise((r) => setTimeout(r, 1))
        if (cs.every((c) => !c.collab.pending && c.collab.status === 'live' && !c.ed.busy) && cs[0].collab.session.rev === cs[1].collab.session.rev) return
      }
      throw new Error('no settle')
    }
    await quiet()
    await run(cs[0], cs[1], quiet)
    for (const c of cs) c.collab.close(), c.client.destroy()
  }
  const steps = (ed: DocxEditor) => (ed as unknown as { history: Step[] }).history
  const ops = (c: Awaited<ReturnType<typeof open>>) => c.collab.session.context().flatMap((e) => e.ops as DocxOp[])

  test('typing that goes on is one step of several ops, an Enter and a deletion over a table one each', async () => {
    await pair(para('Alpha') + table([['t']]) + para('Beta'), async (a, _, quiet) => {
      opInsert(a.ed, at(0, 0), 'x', { label: 'type' })
      opInsert(a.ed, at(0, 1), 'y', { label: 'type' })
      opEnter(a.ed, at(0, 3))
      opDelete(a.ed, at(1, 1, 3, 2))
      await quiet()
      const names = ops(a).map((o) => (o as { id?: string }).id!)
      expect(new Set(names).size).toBe(4)
      expect(steps(a.ed).map((e) => e.ids)).toEqual([names.slice(0, 2), [names[2]], [names[3]]])
    })
  })

  test('collaboration started again on the same document: no name is given twice', async () => {
    const [src, hub] = [await bareDocx(para('Alpha')), new CollabHub()]
    const a = await open(src, hub)
    const quiet = async () => {
      while (a.collab.status !== 'live' || a.collab.pending || a.ed.busy) await new Promise((r) => setTimeout(r, 1))
    }
    const { random } = Math
    Math.random = () => 0.5
    try {
      await quiet()
      opInsert(a.ed, at(0, 0), 'x')
      await quiet()
      a.collab.close()
      a.collab = startCollab(a.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name: 'A' } })
      await quiet()
      opInsert(a.ed, at(0, 1), 'y')
      await quiet()
    } finally {
      Math.random = random
    }
    const names = hub.rooms.get('d')!.log.flatMap((b) => b.ops.map((o) => (o as { id: string }).id))
    expect([names.length, new Set(names).size]).toEqual([2, 2])
    a.collab.close()
    a.client.destroy()
  })

  test('a deletion over a table in equal letters: the one it took out, not the last of them', async () => {
    await pair(para('aa') + table([['t']]) + para('ab'), async (a, b, quiet) => {
      // the second 'a' of the first paragraph; at the same moment the other takes out the first of the last one
      opDelete(b.ed, at(2, 0, 2, 1))
      opDelete(a.ed, at(0, 1, 2, 0))
      await quiet()
      expect(ops(a).map((o) => tracedBy(o).saw!.at)).toEqual([[[expect.stringMatching(/^¶/), 0, 1]], [[expect.stringMatching(/^¶/), 1, 1], [expect.stringMatching(/^T/), -1, 1], [expect.stringMatching(/^¶/), -1, 1]]])
    })
  })

  test('two deletions over the same paragraphs: each says all it took out, both copies alike', async () => {
    await pair(['Alpha', 'Beta', 'Gamma'].map((t) => para(t)).join(''), async (a, b, quiet) => {
      const [p, q, r] = a.st.blocks.map((x) => `¶${(x as Paragraph).pid}`)
      // 'lpha¶Be' and 'eta¶Gam'
      opDelete(a.ed, at(0, 1, 1, 2))
      opDelete(b.ed, at(1, 1, 2, 3))
      await quiet()
      expect(ops(a).map((o) => tracedBy(o).saw)).toEqual([{ rev: 0, at: [[p, 1, 4], [q, -1, 3]] }, { rev: 0, at: [[q, 1, 3], [r, -1, 4]] }])
      expect(ops(b)).toEqual(ops(a))
    })
  })
})
