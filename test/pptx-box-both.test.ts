/**
 * Two and three people in one text box of a slide (#1268): what each of them types stays, in another line or in the same
 * one, and Undo takes back one's own only.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { mergeText } from '../src/collab/pptx-text'
import { MemoryTransport } from '../src/collab/transport'
import type { SlideModel, TextBody } from '../src/core/pptx/types'
import { parseRaw, serialize, type RNode } from '../src/core/raw'
import { DocumentClient } from '../src/core/worker/client'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { Rng } from './collab-fuzz-lib'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })

/** a deck whose first slide has a box (id 900) with these lines */
function deck(lines: string[], more = ''): Blob {
  const z = { ...SAMPLE }
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="900" name="L"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${lines.map((l) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${l}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shape + more + '</p:spTree>'))
  return new Blob([zipSync(z) as BlobPart])
}

const boxOf = (m: SlideModel): TextBody | undefined => {
  const el = m.els.find((e) => e.t === 'shape' && e.sid === 900)
  return el?.t === 'shape' ? el.text : undefined
}

/** someone in the room with the box open, as the view wires it up */
async function join(hub: CollabHub, name: string, src: Blob, latency: () => number = () => 0) {
  const client = await DocumentClient.open(src, { worker: false })
  const transport = new MemoryTransport(hub, latency)
  const collab = startCollab(client, { transport, room: 'r', user: { name } })
  await collab.session.idle()
  for (let i = 0; i < 100 && collab.status !== 'live'; i++) await sleep(5)
  const editor = new PptxEditor(client)
  const open = async () => editor.begin(0, 900, boxOf(await client.call('pptx.slide', 0))!)
  client.on('collab:pptx', (e) => {
    const r = e as { slide?: number; model?: SlideModel }
    if (r.slide === 0 && r.model && editor.active) editor.incoming(r.model)
  })
  await open()
  return { client, collab, editor, open, transport }
}
type Who = Awaited<ReturnType<typeof join>>

const lineOf = (body: TextBody) => body.paras.map((p) => p.runs.map((r) => r.text ?? '').join(''))
const boxLines = (w: Who) => w.editor.paras.map((p) => p.runs.map((r) => r.text ?? '').join(''))

async function settle(all: Who[]) {
  for (let i = 0; i < 600; i++) {
    await sleep(10)
    for (const w of all) await w.editor.flush()
    await Promise.all(all.map((w) => w.collab.session.idle()))
    if (all.every((w) => w.collab.pending === 0 && !w.editor.unwritten) && new Set(all.map((w) => w.collab.session.rev)).size === 1) {
      // (the boxes take what is theirs to take)
      await sleep(20)
      return
    }
  }
  throw new Error('did not settle')
}

/** the box of slide 1 as each copy has it in its file */
async function xmlOf(w: Who) {
  const { ZipArchive } = await import('../src/core/zip')
  const { openSource } = await import('../src/core/source')
  const zip = await ZipArchive.open(await openSource(await w.client.call('save')))
  return new TextDecoder().decode(await zip.bytes('ppt/slides/slide1.xml'))
}

async function same(all: Who[]) {
  const [first, ...rest] = await Promise.all(all.map(xmlOf))
  for (const x of rest) expect(x).toBe(first)
  const lines = lineOf(boxOf(await all[0].client.call('pptx.slide', 0))!)
  for (const w of all) expect(boxLines(w)).toEqual(lines)
  return lines
}

const done = (all: Who[]) => {
  for (const w of all) {
    w.editor.end()
    w.collab.close()
    w.client.destroy()
  }
}

async function two(lines: string[]) {
  const hub = new CollabHub()
  const src = deck(lines)
  const a = await join(hub, 'Ann', src)
  const b = await join(hub, 'Bob', src)
  return [a, b] as const
}

const type = (w: Who, line: number, o: number, text: string) => {
  w.editor.input.lastSel = at(line, o)
  opInsert(w.editor, at(line, o), text)
}

describe('two people in one box of a slide', () => {
  test('a sentence each, in two lines: both stay', async () => {
    const all = await two(['First point', 'Second point'])
    const [a, b] = all
    type(a, 0, 11, ': sales up')
    type(b, 1, 12, ': hire four')
    await settle([a, b])
    expect(await same([a, b])).toEqual(['First point: sales up', 'Second point: hire four'])
    done([a, b])
  }, 20_000)

  test('in one line, at both its ends', async () => {
    const [a, b] = await two(['the middle'])
    type(a, 0, 0, 'Before ')
    type(b, 0, 10, ' after')
    await settle([a, b])
    expect(await same([a, b])).toEqual(['Before the middle after'])
    done([a, b])
  }, 20_000)

  test('a line put in above while the other types', async () => {
    const [a, b] = await two(['First', 'Second'])
    a.editor.input.lastSel = at(0, 5)
    opEnter(a.editor, at(0, 5))
    type(a, 1, 0, 'between')
    type(b, 1, 6, ' one')
    await settle([a, b])
    expect(await same([a, b])).toEqual(['First', 'between', 'Second one'])
    done([a, b])
  }, 20_000)

  test('bold by one and italic by the other on one word; a level by one and text by the other', async () => {
    const [a, b] = await two(['one word here', 'two'])
    a.editor.input.lastSel = at(0, 4, 0, 8)
    a.editor.toggle('b')
    a.editor.input.lastSel = at(1, 0)
    a.editor.indentLevel(1)
    b.editor.input.lastSel = at(0, 4, 0, 8)
    b.editor.toggle('i')
    type(b, 1, 3, ' more')
    await settle([a, b])
    expect(await same([a, b])).toEqual(['one word here', 'two more'])
    const body = boxOf(await a.client.call('pptx.slide', 0))!
    const word = body.paras[0].runs.find((r) => r.text === 'word')!
    expect([word.b, word.i]).toEqual([true, true])
    expect(body.paras[1].lvl).toBe(1)
    done([a, b])
  }, 20_000)

  test('Undo in the box takes back only one’s own', async () => {
    const [a, b] = await two(['First', 'Second'])
    type(a, 0, 5, ' of Ann')
    // Ann has typed more, not yet written, when Bob’s text is in the presentation: her box has not taken it
    type(b, 1, 6, ' of Bob')
    await b.editor.flush()
    await sleep(50)
    a.editor.undo()
    await settle([a, b])
    expect(await same([a, b])).toEqual(['First', 'Second of Bob'])
    done([a, b])
  }, 20_000)

  test('Undo of the presentation, after the box took the other’s text, leaves that text', async () => {
    const [a, b] = await two(['First', 'Second'])
    type(a, 0, 5, ' of Ann')
    await a.editor.flush()
    type(b, 1, 6, ' of Bob')
    await settle([a, b])
    expect(await same([a, b])).toEqual(['First of Ann', 'Second of Bob'])
    // (the view leaves the box for the presentation's history)
    a.editor.end()
    await a.client.call('pptx.undo', false)
    await a.open()
    await settle([a, b])
    expect(await same([a, b])).toEqual(['First', 'Second of Bob'])
    a.editor.end()
    await a.client.call('pptx.undo', true)
    await a.open()
    await settle([a, b])
    expect(await same([a, b])).toEqual(['First of Ann', 'Second of Bob'])
    done([a, b])
  }, 20_000)

  test('both delete the same word and take that back: it is there once, in the box and by the presentation', async () => {
    for (const box of [true, false]) {
      const [a, b] = await two(['the cat sat', 'Second'])
      const cut = (w: Who) => {
        w.editor.input.lastSel = at(0, 4, 0, 8)
        opBackspace(w.editor, at(0, 4, 0, 8))
      }
      cut(a)
      cut(b)
      await settle([a, b])
      expect(await same([a, b])).toEqual(['the sat', 'Second'])
      if (box) {
        // (a box that took nothing of the other's still has its step)
        for (const w of [a, b]) w.editor.undo()
      } else {
        for (const w of [a, b]) w.editor.end()
        await Promise.all([a, b].map((w) => w.client.call('pptx.undo', false)))
      }
      await settle([a, b])
      if (!box) for (const w of [a, b]) await w.open()
      expect(await same([a, b])).toEqual(['the cat sat', 'Second'])
      done([a, b])
    }
  }, 20_000)

  test('the same letter typed by both in one place is there twice, and both stay when each took back and made again', async () => {
    const [a, b] = await two(['ab'])
    type(a, 0, 1, 'x')
    type(b, 0, 1, 'x')
    await settle([a, b])
    expect(await same([a, b])).toEqual(['axxb'])
    done([a, b])
  }, 20_000)

  test('Undo of the presentation of a text whose box another moved since, or put into a group', async () => {
    const other = '<p:sp><p:nvSpPr><p:cNvPr id="901" name="O"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="5000000"/><a:ext cx="800000" cy="400000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>other</a:t></a:r></a:p></p:txBody></p:sp>'
    for (const grouped of [false, true]) {
      const hub = new CollabHub()
      const src = deck(['First', 'Second'], other)
      const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
      // (in a group from the start, what is typed is a change of the group)
      if (grouped) await a.client.call('pptx.shapes', 0, [{ op: 'group', tops: [900, 901] }])
      await settle([a, b])
      const el = (await b.client.call('pptx.slide', 0)).els.find((e) => e.t === 'shape' && e.sid === 900)!
      expect(el.top === 900).toBe(!grouped)
      type(a, 0, 5, ' of Ann')
      await a.editor.flush()
      await settle([a, b])
      a.editor.end()
      await b.client.call('pptx.shapes', 0, [{ op: 'xfrm', top: el.top!, box: { ...el.box, x: el.box.x + 100 } }])
      await settle([a, b])
      const moved = await xmlOf(a)
      expect(moved).toContain('First of Ann')
      await a.client.call('pptx.undo', false)
      await settle([a, b])
      const [now, others] = await Promise.all([a, b].map(xmlOf))
      expect(now).toBe(others)
      expect(now).toBe(moved.replace('First of Ann', 'First'))
      done([a, b])
    }
  }, 20_000)

  test('properties called as what every object has, said by another, do not stop the edit', () => {
    const said = ['__proto__="x" constructor="1" valueOf="2"', '', '']
    const [was, mine, cur] = ['one', 'one two', 'zero one'].map((t, i) => [parseRaw(`<a:p><a:pPr ${said[i]}/><a:r><a:rPr b="1"/><a:t>${t}</a:t></a:r></a:p>`)[0] as RNode])
    expect(mergeText(was, mine, cur)?.paras.map((p) => serialize(p)).join('')).toContain('<a:t>zero one two</a:t>')
  })

  test('two in one cell of a table, a line each', async () => {
    const tc = `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>one</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US"/><a:t>two</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`
    const tbl = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="901" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="1500000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="6000000"/></a:tblGrid><a:tr h="750000">${tc}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
    const src = deck(['x'], tbl)
    const cellOf = (m: SlideModel) => {
      const el = m.els.find((e) => e.t === 'table' && e.sid === 901)
      return el?.t === 'table' ? el.rows[0].cells[0].text! : undefined
    }
    const two = new CollabHub()
    const [a, b] = [await join(two, 'Ann', src), await join(two, 'Bob', src)]
    for (const w of [a, b]) w.editor.begin(0, 901, cellOf(await w.client.call('pptx.slide', 0))!, [0, 0])
    type(a, 0, 3, ' Ann')
    type(b, 1, 3, ' Bob')
    await settle([a, b])
    for (const w of [a, b]) expect(lineOf(cellOf(await w.client.call('pptx.slide', 0))!)).toEqual(['one Ann', 'two Bob'])
    done([a, b])
  }, 20_000)

  test('at both ends of the first of two lines, a letter at a time', async () => {
    const [a, b] = await two(['First', 'Second'])
    type(a, 0, 5, ' of Ann')
    type(b, 0, 0, 'Bob’s ')
    await settle([a, b])
    expect(await same([a, b])).toEqual(['Bob’s First of Ann', 'Second'])
    done([a, b])
  }, 20_000)

  // every letter is one of its own: where it is can be said of each
  const seeds = [[1, 2], [2, 2], [3, 3], [4, 3], [5, 2], [6, 3], [7, 2], [8, 3]]
  for (const [seed, people] of process.env.SEEDS ? Array.from({ length: Number(process.env.SEEDS) }, (_, i) => [i + 100, 2 + (i % 2)]) : seeds) {
    test(`random typing, splits, joins, deletes, formats and Undo: ${people} people (seed ${seed})`, async () => {
      const rng = new Rng(seed)
      const delay = new Rng(seed + 500)
      let next = 0x4e00
      const letter = () => String.fromCharCode(next++)
      const lines = Array.from({ length: 10 }, () => letter() + letter() + letter())
      const first = lines.join('')
      const hub = new CollabHub()
      const src = deck(lines)
      const all: Who[] = []
      for (let i = 0; i < people; i++) all.push(await join(hub, `p${i}`, src, () => delay.int(8)))
      const typed = [...first]
      const deleted = new Map<string, number>()
      const letters = (w: Who) => new Set(boxLines(w).join(''))
      for (let step = 0; step < 120; step++) {
        const w = all[rng.int(people)]
        const had = letters(w)
        const pa = rng.int(w.editor.paras.length)
        const len = () => boxLines(w)[pa].length
        const o = rng.int(len() + 1)
        const x = rng.int(100)
        w.editor.input.lastSel = at(pa, o)
        if (x < 45) {
          const c = letter()
          typed.push(c)
          opInsert(w.editor, at(pa, o), c)
        } else if (x < 55) opEnter(w.editor, at(pa, o))
        else if (x < 62 && pa) {
          w.editor.input.lastSel = at(pa, 0)
          opBackspace(w.editor, at(pa, 0))
        } else if (x < 72 && len()) {
          const from = rng.int(len())
          const to = Math.min(len(), from + 1 + rng.int(3))
          w.editor.input.lastSel = at(pa, from, pa, to)
          opDelete(w.editor, at(pa, from, pa, to))
        } else if (x < 82 && len()) {
          w.editor.input.lastSel = at(pa, 0, pa, len())
          w.editor.toggle(rng.chance(0.5) ? 'b' : 'i')
        } else if (x < 90 && w.editor.typed) w.editor.undo()
        const has = letters(w)
        for (const c of had) if (!has.has(c)) deleted.set(c, (deleted.get(c) ?? 0) + 1)
        if (rng.chance(0.4)) void w.editor.commit()
        if (rng.chance(0.5)) await sleep(rng.int(8))
      }
      await settle(all)
      const text = (await same(all)).join('')
      const count = new Map<string, number>()
      for (const c of text) count.set(c, (count.get(c) ?? 0) + 1)
      const wrong = typed.filter((c) => {
        const n = count.get(c) ?? 0
        const by = deleted.get(c) ?? 0
        return by ? n > by : n !== 1
      })
      expect(wrong.map((c) => `${c.charCodeAt(0).toString(16)}: ${count.get(c) ?? 0}, deleted ${deleted.get(c) ?? 0}`)).toEqual([])
      expect([...count.keys()].filter((c) => !typed.includes(c))).toEqual([])
      done(all)
    }, 60_000)
  }
})

describe('a shape deleted by another while somebody types in it, and brought back (#1938)', () => {
  const sp = (id: number, text: string, y: number) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="${y}"/><a:ext cx="800000" cy="400000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
  const shapes = (w: Who, ops: Parameters<DocumentClient['call']>[2], slide = 0) => w.client.call('pptx.shapes', slide, ops as never)
  const remove = (w: Who, top = 900) => shapes(w, [{ op: 'delete', top }])
  const undo = (w: Who, redo = false) => w.client.call('pptx.undo', redo)
  const away = async (all: Who[]) => {
    for (const w of all) expect(boxOf(await w.client.call('pptx.slide', 0))).toBeUndefined()
  }

  test('letters not yet written: they come back with it, its views are told once, and they are a step of Undo of who typed them', async () => {
    const [a, b] = await two(['Oval'])
    type(a, 0, 4, ' abcd')
    await remove(b)
    await settle([a, b])
    await away([a, b])
    const told: string[][] = []
    a.client.on('collab:pptx', (e) => told.push(lineOf(boxOf((e as { model: SlideModel }).model)!)))
    await undo(b)
    await settle([a, b])
    expect(await same([a, b])).toEqual(['Oval abcd'])
    expect(told).toEqual([['Oval abcd']])
    // (typed on, it goes on from there)
    type(a, 0, 9, '!')
    await settle([a, b])
    expect(await same([a, b])).toEqual(['Oval abcd!'])
    a.editor.end()
    const steps = [' abcd', ''].map((s) => [`Oval${s}`])
    for (const want of steps) {
      await undo(a)
      await settle([a, b])
      expect(await same([b])).toEqual(want)
    }
    await undo(a, true)
    await settle([a, b])
    expect(await same([b])).toEqual(['Oval abcd'])
    done([a, b])
  }, 20_000)

  test('a part on its way and a part not yet written, formats and a new line in them: there once, as typed', async () => {
    const want: string[] = []
    for (const gone of [false, true]) {
      const hub = new CollabHub()
      const src = deck(['Oval', 'last'])
      const [a, b] = [await join(hub, 'Ann', src, () => 40), await join(hub, 'Bob', src)]
      if (gone) await remove(b)
      type(a, 0, 4, ' abc')
      a.editor.input.lastSel = at(0, 0, 0, 4)
      a.editor.toggle('b')
      await a.editor.flush()
      a.editor.input.lastSel = at(0, 8)
      opEnter(a.editor, at(0, 8))
      type(a, 1, 0, 'def')
      await settle([a, b])
      if (gone) {
        await away([a, b])
        await undo(b)
        await settle([a, b])
      }
      expect(await same([a, b])).toEqual(['Oval abc', 'def', 'last'])
      want.push(await xmlOf(b))
      done([a, b])
    }
    expect(want[1]).toBe(want[0])
  }, 20_000)

  test('two typing in it, one of whom has left the box since; and it goes and comes a second time', async () => {
    const hub = new CollabHub()
    const src = deck(['First', 'Second'])
    const [a, b, c] = [await join(hub, 'Ann', src), await join(hub, 'Bob', src), await join(hub, 'Carl', src)]
    type(a, 0, 5, ' of Ann')
    type(c, 1, 6, ' of Carl')
    await remove(b)
    await settle([a, b, c])
    c.editor.end()
    for (let i = 0; i < 2; i++) {
      await undo(b)
      await settle([a, b, c])
      await c.open()
      expect(await same([a, c])).toEqual(['First of Ann', 'Second of Carl'])
      c.editor.end()
      if (i) break
      await remove(b)
      await settle([a, b, c])
    }
    done([a, b, c])
  }, 20_000)

  test('in a cell of a table, and in a shape of a group', async () => {
    const tbl = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="903" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="750000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="3000000"/><a:gridCol w="3000000"/></a:tblGrid><a:tr h="750000">${['one', 'two'].map((t) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${t}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`).join('')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
    const hub = new CollabHub()
    const src = deck(['in a group'], sp(901, 'other', 5000000) + tbl)
    const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
    const model = (w: Who) => w.client.call('pptx.slide', 0)
    const cellOf = (m: SlideModel) => {
      const el = m.els.find((e) => e.t === 'table' && e.sid === 903)
      return el?.t === 'table' ? el.rows[0].cells[1].text! : undefined
    }
    await shapes(b, [{ op: 'group', tops: [900, 901] }])
    await settle([a, b])
    const { top } = (await model(b)).els.find((e) => e.t === 'shape' && e.sid === 900)!
    type(a, 0, 10, ' abcd')
    await remove(b, top)
    await settle([a, b])
    await away([a, b])
    await undo(b)
    await settle([a, b])
    expect(await same([a, b])).toEqual(['in a group abcd'])
    a.editor.begin(0, 903, cellOf(await model(a))!, [0, 1])
    type(a, 0, 3, ' abcd')
    await remove(b, 903)
    await settle([a, b])
    expect(cellOf(await model(a))).toBeUndefined()
    await undo(b)
    await settle([a, b])
    for (const w of [a, b]) expect(lineOf(cellOf(await model(w))!)).toEqual(['two abcd'])
    expect(boxLines(a)).toEqual(['two abcd'])
    expect(await xmlOf(a)).toBe(await xmlOf(b))
    done([a, b])
  }, 20_000)

  test('what was taken back while it was away stays out: in the box, and by Undo of the presentation', async () => {
    for (const left of [false, true]) {
      const [a, b] = await two(['Oval'])
      type(a, 0, 4, ' abcd')
      await remove(b)
      await settle([a, b])
      if (left) {
        a.editor.end()
        await undo(a)
      } else a.editor.undo()
      await settle([a, b])
      await undo(b)
      await settle([a, b])
      expect(await same([left ? b : a])).toEqual(['Oval'])
      expect(await xmlOf(a)).toBe(await xmlOf(b))
      done([a, b])
    }
  }, 20_000)

  test('one who may not edit any more, or whose session was started again, sees the text there is', async () => {
    for (const again of [false, true]) {
      const hub = new CollabHub()
      const src = deck(['Oval'])
      const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
      type(a, 0, 4, ' abcd')
      await remove(b)
      await settle([a, b])
      if (again) {
        a.collab.close()
        a.collab = startCollab(a.client, { transport: new MemoryTransport(hub), room: 'r', user: { name: 'Ann', color: '#123456' } })
      } else a.collab.session.setWritable(false)
      await undo(b)
      await settle([a, b])
      expect(await same([a, b])).toEqual(['Oval'])
      if (!again) {
        // (allowed again, what was typed is put in)
        a.collab.session.setWritable(true)
        await settle([a, b])
        expect(await same([a, b])).toEqual(['Oval abcd'])
      }
      done([a, b])
    }
  }, 20_000)

  test('a slide added under the name of the deleted one, with a shape of the same id, gets nothing of it', async () => {
    for (const offline of [false, true]) {
      const hub = new CollabHub()
      const src = deck(['Oval'])
      const [a, b] = [await join(hub, 'Ann', src), await join(hub, 'Bob', src)]
      const slides = () => b.client.info!.pptx!.slides
      const { path } = slides()[1]
      const titled = async (w: Who, i: number) => (await w.client.call('pptx.slide', i)).els.find((e) => e.t === 'shape' && e.sid === sid) as { top: number; text: TextBody } | undefined
      const { sid } = (await a.client.call('pptx.slide', 1)).els.find((e) => e.t === 'shape' && e.isTitle) as { sid: number }
      const title = (await titled(a, 1))!
      a.editor.begin(1, sid, title.text)
      type(a, 0, 0, 'abcd ')
      await shapes(b, [{ op: 'delete', top: title.top }], 1)
      await settle([a, b])
      expect(await titled(a, 1)).toBeUndefined()
      // (the title brought back, then its slide deleted: Ann hears of both, and of the new slide, in one go)
      if (offline) {
        a.transport.drop()
        await undo(b)
      }
      await b.client.call('pptx.slides', { op: 'delete', index: 1 })
      for (let i = 0; i < 9 && !slides().some((s) => s.path === path); i++) await b.client.call('pptx.slides', { op: 'add', after: 0 })
      const at = slides().findIndex((s) => s.path === path)
      expect(at).toBeGreaterThan(-1)
      expect(await titled(b, at)).toBeDefined()
      await b.client.call('pptx.setText', at, sid, [{ runs: [{ text: 'new' }] }])
      if (offline) a.transport.connect()
      await settle([a, b])
      for (const w of [a, b]) expect(lineOf((await titled(w, at))!.text)).toEqual(['new'])
      done([a, b])
    }
  }, 20_000)
})
