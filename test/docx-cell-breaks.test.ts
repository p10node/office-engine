/**
 * A page break or a column break in a table cell (#1735): Word breaks nothing there, the text goes on in its line. The
 * break is a character of the text all the same: it stays in the file, and can be deleted.
 */
import { expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { Block, Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { opBackspace, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, para, table } from './docx-builder'
import { docxRoom } from './docx-room'
import { caret, load, textOf } from './docx-table-harness'

const BR = { page: '<w:br w:type="page"/>', column: '<w:br w:type="column"/>' }
const run = (x: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}${x}</w:r>`
const t = (s: string) => `<w:t xml:space="preserve">${s}</w:t>`
const cell = (...runs: string[]) => table([['here', 'beside']]).replace(para('here'), `<w:p>${runs.join('')}</w:p>`)
const inCell = (blocks: Block[]) => (blocks.find((b) => b.t === 'tbl') as Extract<Block, { t: 'tbl' }>).rows[0].cells[0].blocks as Paragraph[]
/** the paragraphs of the first cell, "|" for what is no text */
const shown = (blocks: Block[]) => inCell(blocks).map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : '|')).join(''))
const brs = (xml: string) => xml.match(/<w:t(?: [^>]*)?>[^<]*|<w:br w:type="\w+"\/>/g)!.map((x) => (x.startsWith('<w:br') ? '|' : x.replace(/<[^>]*>/, ''))).join('')

for (const kind of ['page', 'column'] as const) {
  test(`a ${kind} break in a cell: one paragraph, its text goes on; written as it was`, async () => {
    for (const [body, want] of [
      [cell(run(t('one')), run(BR[kind]), run(t('two'))), 'one|two'],
      [cell(run(t('one') + BR[kind] + t('two'))), 'one|two'],
      [cell(run(BR[kind])), '|'],
      [cell(run(BR[kind] + BR[kind] + t('x'), '<w:b/>')), '||x'],
    ] as const) {
      const d = await load(await bareDocx(body + para('z')))
      expect(shown(d.blocks)).toEqual([want])
      expect(inCell(d.blocks).some((p) => p.pb || p.br)).toBe(false)
      const was = brs(await d.xml())
      // text put in before and behind it, and taken back
      opInsert(d.ed, caret('0.0.0.0', 0), 'A')
      await d.settle()
      opInsert(d.ed, caret('0.0.0.0', want.length + 1), 'B')
      await d.settle()
      expect(shown(d.blocks)).toEqual([`A${want}B`])
      expect(brs(await d.xml())).toBe(`A${want}Bbesidez`)
      d.ed.undo()
      await d.settle()
      d.ed.undo()
      await d.settle()
      expect(brs(await d.xml())).toBe(was)
      d.close()
    }
  })

  test(`a ${kind} break in a cell is deleted as a character, and comes back`, async () => {
    const d = await load(await bareDocx(cell(run(t('one') + BR[kind] + t('two'))) + para('z')))
    opBackspace(d.ed, caret('0.0.0.0', 4))
    await d.settle()
    expect(shown(d.blocks)).toEqual(['onetwo'])
    expect(brs(await d.xml())).toBe('onetwobesidez')
    d.ed.undo()
    await d.settle()
    expect(brs(await d.xml())).toBe('one|twobesidez')
    opDeleteForward(d.ed, caret('0.0.0.0', 3))
    await d.settle()
    expect(shown(d.blocks)).toEqual(['onetwo'])
    d.ed.undo()
    await d.settle()
    // Enter beside it: it goes with the text behind it
    opEnter(d.ed, caret('0.0.0.0', 3))
    await d.settle()
    expect(shown(d.blocks)).toEqual(['one', '|two'])
    const again = await d.reopen()
    expect(shown(again.blocks)).toEqual(['one', '|two'])
    again.close()
    d.close()
  })
}

test('with track changes: the break is marked as deleted, and rejecting has it back', async () => {
  const d = await load(await bareDocx(cell(run(t('one')), run(BR.page), run(t('two'))) + para('z')))
  d.ed.tracking = true
  opBackspace(d.ed, caret('0.0.0.0', 4))
  await d.settle()
  expect(await d.xml()).toMatch(/<w:del [^>]*><w:r><w:br w:type="page"\/><\/w:r><\/w:del>/)
  const again = await d.reopen()
  expect(shown(again.blocks)).toEqual(['one|two'])
  expect(inCell(again.blocks)[0].runs[1].tc?.k).toBe('del')
  again.close()
  d.close()
})

test('a break in a text box is what it was, in a cell too', async () => {
  const box = `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:textbox><w:txbxContent><w:p>${run(t('b') + BR.page + t('c'))}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
  const d = await load(await bareDocx(cell(box) + `<w:p>${box}</w:p>`))
  const inBox = (p: Paragraph) => p.runs.flatMap((r) => (r.t === 'box' ? r.blocks : [])).map((b) => (b.t === 'p' ? textOf(b) : b.t))
  expect(inBox(d.blocks[1] as Paragraph)).toEqual(['b', 'c'])
  expect(inBox(inCell(d.blocks)[0])).toEqual(['b', 'c'])
  d.close()
})

test('in a room: both write beside the break, and one joins from the snapshot', async () => {
  const body = para('One') + cell(run(t('one') + BR.page + t('two')), run(BR.column)) + para('z')
  const { a, b, shows } = await docxRoom(body, shown)
  opInsert(a.ed, caret('1.0.0.0', 3), 'A')
  opInsert(b.ed, caret('1.0.0.0', 4), 'B')
  expect(await shows()).toEqual(['oneA|Btwo|'])
  opBackspace(a.ed, caret('1.0.0.0', 5))
  opInsert(b.ed, caret('1.0.0.0', 10), 'C')
  expect(await shows()).toEqual(['oneABtwo|C'])
  a.ed.undo()
  expect(await shows()).toEqual(['oneA|Btwo|C'])

  const hub = new CollabHub()
  const src = await bareDocx(body)
  const join = async (base = 0) => {
    const d = await load(src)
    registerHost(d.client, 'docx', { editor: d.ed, st: d.st } as any)
    const collab = startCollab(d.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name: 'Ann' }, base })
    return { ...d, collab }
  }
  const copies = [await join(), await join()]
  const same = async () => {
    for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
      await new Promise((r) => setTimeout(r, 2))
      if (i > 5 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1) break
    }
    const [first, ...rest] = await Promise.all(copies.map(async (c) => ({ shown: shown(c.blocks), digest: await c.client.direct('collab.digest'), xml: await c.xml() })))
    for (const x of rest) expect(x).toEqual(first)
    return first.shown
  }
  await same()
  opBackspace(copies[0].ed, caret('1.0.0.0', 4))
  opInsert(copies[1].ed, caret('1.0.0.0', 7), 'x')
  expect(await same()).toEqual(['onetwox|'])
  const server = await DocumentClient.open(src, { worker: false })
  const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('d')!.log, fresh: () => DocumentClient.open(src, { worker: false }) })))
  server.destroy()
  expect(hub.snapshot('d', snap)).toBe(true)
  copies.push(await join(snap.seq))
  await same()
  copies[0].ed.undo()
  opEnter(copies[2].ed, caret('1.0.0.0', 0))
  expect(await same()).toEqual(['', 'one|twox|'])
  for (const c of copies) (c.collab.close(), c.close())
})

test('text copied from a cell with such a break has none in the body, and keeps it in another cell', async () => {
  const d = await load(await bareDocx(cell(run(t('one') + BR.page + t('two') + BR.column)) + para('z') + para('')))
  const data = new Map<string, string>()
  const dt = { files: [], setData: (k: string, v: string) => data.set(k, v), getData: (k: string) => data.get(k) ?? '' } as unknown as DataTransfer
  d.ed.copy({ a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.0.0.0', o: 8 } }, dt, false)
  d.ed.pasteRich(caret('2', 0), dt)
  await d.settle()
  d.ed.pasteRich(caret('0.0.1.0', 0), dt)
  await d.settle()
  expect(textOf(d.blocks[2])).toBe('onetwo')
  expect(brs(await d.xml())).toBe('one|two|one|two|besidezonetwo')
  const again = await d.reopen()
  expect(again.blocks.map((b) => (b.t === 'p' ? textOf(b) : b.t))).toEqual(d.blocks.map((b) => (b.t === 'p' ? textOf(b) : b.t)))
  again.close()
  d.close()
})
