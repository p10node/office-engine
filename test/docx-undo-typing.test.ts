/** What typing one Undo takes back: letters typed on from where the last one left the caret, not those of another place. */
import { afterEach, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'

const open: { destroy(): void }[] = []
afterEach(() => open.splice(0).forEach((x) => x.destroy()))

async function load(...lines: string[]) {
  const client = await DocumentClient.open(await bareDocx(lines.map((l) => para(l)).join('')), { worker: false })
  open.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  const text = () => st.blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : '')).join('|')
  return { ed, text }
}
const range = (o: number, p: number): Sel => ({ a: { pa: '0', o }, f: { pa: '0', o: p } })
/** types `s` letter by letter, the caret at `o` */
const type = (ed: DocxEditor, o: number, s: string) =>
  [...s].forEach((c, i) => {
    ed.input.lastSel = range(o + i, o + i)
    opInsert(ed, range(o + i, o + i), c)
  })

test('letters typed one after the other are one step', async () => {
  const { ed, text } = await load('Alpha bravo charlie')
  type(ed, 5, '111')
  expect(text()).toBe('Alpha111 bravo charlie')
  ed.undo()
  expect(text()).toBe('Alpha bravo charlie')
  ed.redo()
  expect(text()).toBe('Alpha111 bravo charlie')
})

test('typing in another place of the paragraph is a step of its own', async () => {
  const { ed, text } = await load('Alpha bravo charlie')
  type(ed, 5, '111')
  type(ed, 22, '222')
  expect(text()).toBe('Alpha111 bravo charlie222')
  ed.undo()
  expect(text()).toBe('Alpha111 bravo charlie')
  // and before what was typed first
  type(ed, 0, '3')
  expect(text()).toBe('3Alpha111 bravo charlie')
  ed.undo()
  expect(text()).toBe('Alpha111 bravo charlie')
  ed.undo()
  expect(text()).toBe('Alpha bravo charlie')
})

test('a replacement of the letters just typed goes on with the step (keyboards that correct the letter before)', async () => {
  const { ed, text } = await load('Alpha')
  type(ed, 5, 'aa')
  ed.input.lastSel = range(5, 7)
  opInsert(ed, range(5, 7), 'â')
  type(ed, 6, 'n')
  expect(text()).toBe('Alphaân')
  ed.undo()
  expect(text()).toBe('Alpha')
})

test('the same with changes tracked', async () => {
  const { ed, text } = await load('Alpha bravo')
  ed.setTracking(true)
  type(ed, 5, '11')
  type(ed, 13, '22')
  expect(text()).toBe('Alpha11 bravo22')
  ed.undo()
  expect(text()).toBe('Alpha11 bravo')
  ed.undo()
  expect(text()).toBe('Alpha bravo')
})
