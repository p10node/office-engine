/** Undo and Redo of tracked replacements in a shared document tell the room the exact cuts (#1174) */
import { afterEach, describe, expect, setSystemTime, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import type { Sel } from '../src/react/edit/rich'
import { para } from './docx-builder'
import { docxRoom } from './docx-room'

const sel = (a: string, o: number, f: string, e: number): Sel => ({ a: { pa: a, o }, f: { pa: f, o: e } })
const original = (blocks: Block[]) =>
  blocks.map((p) => (p.t === 'p' ? p.runs.filter((r) => !r.tc || (r.tc.k !== 'ins' && !r.tc.ins)).map((r) => (r.t === 'text' ? r.text : '')).join('') : ''))
const marked = (blocks: Block[]) =>
  blocks.map((p) => {
    if (p.t !== 'p') return ''
    let out = ''
    let kind = ''
    let buf = ''
    const close = () => {
      if (buf) out += kind === 'ins' ? '[+' + buf + ']' : kind === 'del' ? '[-' + buf + ']' : buf
      buf = ''
    }
    for (const r of p.runs) {
      const k = r.tc?.k ?? ''
      if (k !== kind) {
        close()
        kind = k
      }
      buf += r.t === 'text' ? r.text : ''
    }
    close()
    return out
  })

let clock = 0
afterEach(() => setSystemTime())
/** the next edit is a step of its own */
const later = () => {
  clock += 5000
  setSystemTime(new Date(clock))
}

async function room(body: string) {
  const r = await docxRoom(body, marked)
  clock = Date.now()
  setSystemTime(new Date(clock))
  r.a.ed.author = () => 'Ann'
  r.b.ed.author = () => 'Bob'
  r.a.ed.setTracking(true)
  r.b.ed.setTracking(true)
  await r.shows()
  return r
}

describe('Undo and Redo of a tracked replacement at the same moment as another edit', () => {
  test('Undo keeps the original letters', async () => {
    const { a, b, shows } = await room(para('abc') + para('de'))
    b.ed.input.lastSel = sel('1', 2, '1', 2)
    b.ed.insertText('A')
    await shows()

    b.ed.input.lastSel = sel('0', 2, '1', 3)
    b.ed.insertText('c')
    b.ed.undo()
    a.ed.input.lastSel = sel('0', 2, '1', 1)
    a.ed.insertText('X')
    await shows()
    for (const c of [a, b]) expect(original(c.blocks)).toEqual(['abc', 'de'])
    a.ed.review(false, true)
    await shows()
    for (const c of [a, b]) expect(original(c.blocks)).toEqual(['abc', 'de'])
  })

  test('Redo keeps the original letters', async () => {
    const { a, b, shows } = await room(para('abc') + para('de'))
    b.ed.input.lastSel = sel('1', 2, '1', 2)
    b.ed.insertText('A')
    await shows()
    b.ed.input.lastSel = sel('0', 2, '1', 3)
    b.ed.insertText('c')
    await shows()
    b.ed.undo()
    await shows()

    b.ed.redo()
    a.ed.input.lastSel = sel('0', 2, '1', 1)
    a.ed.insertText('X')
    await shows()
    for (const c of [a, b]) expect(original(c.blocks)).toEqual(['abc', 'de'])
    a.ed.review(false, true)
    await shows()
    for (const c of [a, b]) expect(original(c.blocks)).toEqual(['abc', 'de'])
  })
})

describe("Undo in one paragraph after another person's edit of it", () => {
  test.each([0, 5, 13])('Undo and Redo of a tracked deletion keep Bob’s typing at offset %i', async (at) => {
    const { a, b, shows } = await room(para('Pay ten euros'))
    a.ed.input.lastSel = sel('0', 4, '0', 7)
    a.ed.deleteSelection()
    expect(await shows()).toEqual(['Pay [-ten] euros'])
    b.ed.input.lastSel = sel('0', at, '0', at)
    b.ed.insertText('X')
    const edited = await shows()
    a.ed.undo()
    const text = 'Pay ten euros'
    expect(await shows()).toEqual([text.slice(0, at) + '[+X]' + text.slice(at)])
    a.ed.redo()
    expect(await shows()).toEqual(edited)
  })

  test('Redo does not strike text inserted after Undo', async () => {
    const { a, b, shows } = await room(para('Pay ten euros'))
    a.ed.input.lastSel = sel('0', 4, '0', 7)
    a.ed.deleteSelection()
    await shows()
    a.ed.undo()
    expect(await shows()).toEqual(['Pay ten euros'])
    b.ed.setTracking(false)
    b.ed.input.lastSel = sel('0', 5, '0', 5)
    b.ed.insertText('X')
    await shows()
    a.ed.redo()
    expect(await shows()).toEqual(['Pay [-t]X[-en] euros'])
  })

  test.each(['start', 'end'] as const)("Bob's Undo and Redo keep what Ann typed at the %s", async (where) => {
    const { a, b, shows } = await room(para('xyabc'))
    a.ed.setTracking(false)
    b.ed.input.lastSel = sel('0', 5, '0', 5)
    b.ed.insertText('A')
    await shows()
    // not one step with the typing before it
    later()
    b.ed.input.lastSel = sel('0', 4, '0', 6)
    b.ed.insertText('c')
    expect(await shows()).toEqual(['xyab[-c][+c]'])

    const at = where === 'start' ? 0 : 6
    a.ed.input.lastSel = sel('0', at, '0', at)
    a.ed.insertText('W')
    const edited = where === 'start' ? ['Wxyab[-c][+c]'] : ['xyab[-c][+c]W']
    expect(await shows()).toEqual(edited)

    b.ed.undo()
    expect(await shows()).toEqual(where === 'start' ? ['Wxyab[-c][+A]'] : ['xyab[-c][+A]W'])
    b.ed.redo()
    expect(await shows()).toEqual(edited)
    b.ed.undo()
    expect(await shows()).toEqual(where === 'start' ? ['Wxyab[-c][+A]'] : ['xyab[-c][+A]W'])
  })
})

test('more typing merged into a tracked edit is undone and redone as a whole', async () => {
  const { b, shows } = await room(para('xabc'))
  b.ed.input.lastSel = sel('0', 4, '0', 4)
  b.ed.insertText('c')
  await shows()
  later()
  b.ed.input.lastSel = sel('0', 3, '0', 5)
  b.ed.insertText('c')
  await shows()
  b.ed.input.lastSel = sel('0', 5, '0', 5)
  b.ed.insertText('Z')
  expect(await shows()).toEqual(['xab[-c][+cZ]'])

  const cuts: unknown[] = []
  const commit = b.ed.onCommit
  b.ed.onCommit = (e) => {
    if (e.kind === 'paras') cuts.push(e.cuts)
    commit?.(e)
  }
  b.ed.undo()
  expect(await shows()).toEqual(['xabc[+c]'])
  b.ed.redo()
  expect(await shows()).toEqual(['xab[-c][+cZ]'])
  // the first letter's cuts do not describe all the letters typed: the room is not told them
  expect(cuts).toEqual([undefined, undefined])
})
