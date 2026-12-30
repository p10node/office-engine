import { describe, expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { CollabHub } from '../src/collab/hub'
import { registerHost } from '../src/collab/hosts'
import { compact, startCollab, type Collab } from '../src/collab'
import { diffRuns } from '../src/collab/docx'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun } from '../src/react/edit/rich'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { wordDocx } from './comments-builder'
import { bareDocx, para } from './docx-builder'
import { idsTwice } from './collab-fuzz-docx'
import { genParagraph } from '../src/core/docx/writer'
import { paraSpec } from '../src/core/docx/spec'
import type { DocxDocument } from '../src/core/docx/parser'

const S = (n: string) => `${import.meta.dir}/../playground/public/samples/${n}`
// (a picture's size is read by the browser's Image, which the tests do not have: every picture is 1 × 1)
if (!('Image' in globalThis)) {
  ;(globalThis as Record<string, unknown>).Image = class {
    naturalWidth = 1
    naturalHeight = 1
    onload?: () => void
    set src(_: string) {
      queueMicrotask(() => this.onload?.())
    }
  }
}
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

/** `lag`: ms the engine takes to answer an edit, as a worker does (an edit made meanwhile is sent before the answer is back) */
async function load(src: Blob, lag = 0) {
  const client = await DocumentClient.open(src, { worker: false })
  if (lag) {
    const direct = client.direct.bind(client) as (m: string, ...a: unknown[]) => Promise<unknown>
    client.direct = ((m: string, ...a: unknown[]) => direct(m, ...a).then(async (r) => (m === 'docx.edit' ? (await sleep(lag), r) : r))) as typeof client.direct
  }
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  return { client, st }
}

async function open(hub: CollabHub, name: string, latency: () => number, src: Blob = Bun.file(S('sample.docx')) as unknown as Blob, lag = 0) {
  const { client, st } = await load(src, lag)
  const editor = new DocxEditor(client, st, () => {})
  registerHost(client, 'docx', { editor, st })
  const transport = new MemoryTransport(hub, latency)
  const collab = startCollab(client, { transport, room: 'd', user: { name } })
  return { client, st, editor, collab, transport }
}

async function settle(cs: Collab[]) {
  for (let i = 0; i < 300; i++) {
    await sleep(10)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** every part of a saved file, by name, as text */
async function partsOf(saved: Blob): Promise<Map<string, string>> {
  const zip = await ZipArchive.open(new BlobSource(saved))
  const out = new Map<string, string>()
  for (const { name } of zip.list()) out.set(name, new TextDecoder().decode(await zip.bytes(name)))
  return out
}

/** where two saved files differ first, said for a human (undefined: they hold the same parts, byte for byte) */
async function savedDiff(a: Blob, b: Blob): Promise<string | undefined> {
  const [pa, pb] = await Promise.all([partsOf(a), partsOf(b)])
  const names = [...new Set([...pa.keys(), ...pb.keys()])].sort()
  for (const n of names) {
    const x = pa.get(n)
    const y = pb.get(n)
    if (x === y) continue
    if (x === undefined || y === undefined) return `${n}: only in ${x === undefined ? 'the second' : 'the first'}`
    let k = 0
    while (k < x.length && x[k] === y[k]) k++
    return `${n} @${k}\n  first:  ${x.slice(Math.max(0, k - 160), k + 200)}\n  second: ${y.slice(Math.max(0, k - 160), k + 200)}`
  }
  return undefined
}

/**
 * The paragraphs whose XML the worker holds is not what the editor's model of them writes: the two halves of a copy out
 * of step (a write lost, or a model changed by an answer that did not come from what it wrote). Read from the engine
 * itself (a test's look inside the client).
 */
async function outOfStep(x: { client: DocumentClient; st: DocState; editor: DocxEditor }): Promise<string[]> {
  while (x.editor.busy) await sleep(5)
  const doc = (x.client as unknown as { engine: { docx: DocxDocument } }).engine.docx
  const all = flat(x.st.blocks)
  const out: string[] = []
  for (const pid of new Set(all.map((p) => p.pid))) {
    const held = pid === undefined ? undefined : doc.genXml.get(pid)
    if (held === undefined) continue
    const now = (await genParagraph(doc, { ...paraSpec(all.filter((p) => p.pid === pid)), pristine: false })).xml
    if (now === held) continue
    let k = 0
    while (now[k] === held[k]) k++
    out.push(`${pid}: ${runsText(all.find((p) => p.pid === pid)!.runs as RRun[]).slice(0, 60)}`)
    if (process.env.DEBUG_COLLAB) console.log(`  out of step ${pid}\n    worker: ${held.slice(Math.max(0, k - 160), k + 200)}\n    model:  ${now.slice(Math.max(0, k - 160), k + 200)}`)
  }
  return out
}

/** a run as debugging output says it: its text, and its link, comments and tracked change when it has them */
const said = (r: Inline): string => {
  if (r.t !== 'text') return r.t
  const tc = r.tc ? `${r.tc.k}:${r.tc.author}${r.tc.ins ? `/ins:${r.tc.ins.author}` : ''}` : ''
  const marks = [r.lk && r.lk.slice(2, 8), r.cm?.length && 'cm:' + r.cm.join(','), tc].filter(Boolean).join(' ')
  return JSON.stringify(r.text) + (marks ? `[${marks}]` : '')
}

/** `v` as JSON with its keys in order and undefined ones left out: two copies' records compared by what they hold */
const canon = (v: unknown): string =>
  JSON.stringify(v, (_k, x) => (x && typeof x === 'object' && !Array.isArray(x) ? Object.fromEntries(Object.keys(x).sort().map((k) => [k, (x as Record<string, unknown>)[k]])) : x))

/**
 * How a copy shows its paragraphs (what is not written but worked out from what is): each one's look, style, list marker,
 * and the look of each character. Two copies holding the same document show it the same.
 */
const shown = (st: DocState): string[] =>
  flat(st.blocks).map((p) =>
    canon({ pid: p.pid, ps: p.ps, sid: p.sid, marker: p.marker, lst: p.lst, ilvl: p.ilvl, chars: p.runs.flatMap((r) => (r.t === 'text' ? [...r.text].map(() => canon(r.s)) : [r.t])) }),
  )

/** the paragraphs, those of tables' cells included, in order */
const flat = (blocks: Block[]): Paragraph[] => blocks.flatMap((b) => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => flat(c.blocks))) : []))

const text = (blocks: Block[]): string[] =>
  blocks.flatMap((b) => (b.t === 'p' ? [`${b.pid}|${b.sid ?? ''}|${runsText(b.runs as RRun[])}`] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => text(c.blocks))) : []))

/** editable top-level paragraphs */
const editable = (st: DocState) => st.blocks.map((b, i) => [b, i] as const).filter(([b]) => b.t === 'p' && b.pid !== undefined && !b.ro) as [Paragraph, number][]

/**
 * What a step of the fuzz test does is told by a number drawn for it: insert < 0.45 < delete < 0.6 < Enter < 0.7 < join
 * < 0.77 < bold < 0.85 < link < 0.87 < table < 0.89 < cell < 0.92 < undo < 0.96 < redo. A mix maps that number: the
 * usual one leaves it alone, the others draw more of what the usual one hardly ever puts together.
 */
const MIXES = {
  plain: { steps: 120, map: (x: number) => x },
  // half the steps insert a table, type in a cell, undo or redo: 49 of 1000 seeds differed before #95 (a table put in
  // twice by a redo, an undo that took a collaborator's table, an empty paragraph left in the file)
  tables: { steps: 160, map: (x: number) => (x < 0.5 ? 0.87 + (x / 0.5) * 0.13 : (x - 0.5) / 0.5) },
  // typing in cells, undo and redo, a table now and then: 3 of 1500 seeds differed before #95 (typing in a cell of a
  // table whose removal was still on its way)
  cells: { steps: 120, map: (x: number) => (x < 0.08 ? 0.88 : x < 0.5 ? 0.9 : x < 0.75 ? 0.93 : 0.97) },
  // a third of the steps put a comment on text, a picture in, make a list, or start / stop tracking changes; the
  // others are those of the usual mix (what a save numbers: comments, pictures, lists, suggestions)
  rich: { steps: 120, map: (x: number) => x },
  // a third of the steps change the document as a whole or bring blocks in: the page's margins, a header or footer, a
  // paragraph's style (and a style updated from one), a paste of paragraphs (a table now and then); the others are
  // those of the usual mix
  doc: { steps: 120, map: (x: number) => x },
}
type Mix = keyof typeof MIXES

/**
 * The seeds of each mix. A seed says what is tried, not how the timers interleave it: a rare difference shows in one
 * run of thousands. `FUZZ_SEEDS=3000 FUZZ_MIX=tables bun test test/collab-docx.test.ts -t converge` runs that many
 * seeds of one mix (from `FUZZ_FROM`, 1 if not given) instead; `FUZZ_MIX` alone, the suite's seeds of that mix. See
 * docs/development.md.
 */
const SUITE: [Mix, number[]][] = [
  ['plain', [3, 8, 21, 55, 77, 101, 131, 202]],
  ['tables', [25, 42, 134, 141, 145, 211]],
  ['cells', [99, 334, 961, 1122]],
  // each failed while runs covered by different comment threads were written as one (a thread lost on the copy that
  // converted the paragraph: its worker and its model out of step); 3064 one run in five while runs were alike when the
  // first's keys were (a deletion of a collaborator's insertion joined a plain deletion, and lost that insertion)
  ['rich', [8, 14, 25, 39, 42, 43, 3064]],
  // each failed while runs that looked alike under their paragraph's style joined, though their own properties differed
  // (bold of the run's own under a bold style taken for the style's: lost, and the copies' files told apart)
  ['doc', [1, 2, 5, 6, 11, 15]],
]
const RUNS = ((): [Mix, number[]][] => {
  const { FUZZ_MIX: only, FUZZ_SEEDS: seeds, FUZZ_FROM: first } = process.env
  // (said, not passed over: a sweep that runs the suite's few seeds, or none, looks like one that found nothing)
  if (only !== undefined && !Object.hasOwn(MIXES, only)) throw new Error(`FUZZ_MIX: ${only} is not one of ${Object.keys(MIXES).join(', ')}`)
  const count = seeds === undefined ? 0 : Number(seeds)
  const from = first === undefined ? 1 : Number(first)
  if (!Number.isInteger(count) || count < 0 || !Number.isInteger(from) || from < 0) throw new Error('FUZZ_SEEDS and FUZZ_FROM are whole numbers, 0 or more')
  if (count) return [[(only ?? 'plain') as Mix, Array.from({ length: count }, (_, i) => from + i)]]
  return only ? SUITE.filter(([mix]) => mix === only) : SUITE
})()

test('an emoji replaced by one with the same first UTF-16 unit is sent whole', () => {
  const run = (text: string): Inline[] => [{ t: 'text', text, s: {} }]
  expect(diffRuns(run('a😀b'), run('a😂b'))).toEqual({ at: 1, del: 2, ins: run('😂') })
  expect(diffRuns(run('a😀b'), run('a\u{1fa00}b'))).toEqual({ at: 1, del: 2, ins: run('\u{1fa00}') })
})

describe('collab docx', () => {
  for (const [mix, start] of RUNS.flatMap(([m, seeds]) => seeds.map((s) => [m, s] as const))) {
    test(`concurrent typing, splitting, joining and formatting converge (seed ${start}${mix === 'plain' ? '' : `, mostly ${mix}`})`, async () => {
      // the steps come from their own stream, so a seed always gives the same script; the latencies, drawn whenever a
      // message happens to be sent, have theirs (drawn from one stream they moved every step after them)
      const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)
      const rand = lcg(start)
      const delay = lcg(start + 1000)
      const hub = new CollabHub()
      const a = await open(hub, 'Ann', () => Math.floor(delay() * 6))
      const b = await open(hub, 'Bob', () => Math.floor(delay() * 6))
      await settle([a.collab, b.collab])
      // the steps taken, said when the copies differ: the interleaving comes from the timers and is not replayed
      const steps: string[] = []
      // steps that typed in a cell: the mix made of those must have had a table to type in
      let inCells = 0
      for (let i = 0; i < MIXES[mix].steps; i++) {
        const who = rand() < 0.5 ? a : b
        const paras = editable(who.st)
        // both users often work in the same few paragraphs
        const [p, bi] = paras[Math.floor(rand() * Math.min(paras.length, 4))]
        const pa = String(bi)
        const n = plen(p.runs as RRun[])
        const o = Math.floor(rand() * (n + 1))
        const at = (o: number) => ({ a: { pa, o }, f: { pa, o } })
        if (mix === 'doc' && rand() < 0.35) {
          const y = rand()
          const name = who === a ? 'Ann' : 'Bob'
          steps.push(`${i} ${name} doc y=${y.toFixed(3)} ${p.pid}@${o}/${n} block ${bi}`)
          if (y < 0.15) void who.editor.setPage({ ml: 50 + (i % 4) * 10, mr: 50 + (i % 3) * 10 })
          else if (y < 0.3) void who.editor.setHeaderFooter({ parts: { [y < 0.22 ? 'header' : 'footer']: [{ text: y < 0.22 ? `${name} ${i}` : '{PAGE}', align: 'center' }] } })
          else if (y < 0.5) {
            who.editor.input.lastSel = at(o)
            void who.editor.applyCanon((['h1', 'h2', 'title', 'normal'] as const)[i % 4])
          } else if (y < 0.6 && n > 1) {
            who.editor.input.lastSel = { a: { pa, o: 0 }, f: { pa, o: Math.min(n, 3) } }
            who.editor.toggle('i')
            if (p.sid) void who.editor.updateStyle(p.sid)
          } else {
            const table = y > 0.9 ? `<table><tr><td>t${i}</td><td>u</td></tr></table>` : ''
            const html = `<p><b>${name[0]}p${i}</b> pasted</p>${table}<p>after ${i}</p>`
            const data = { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer
            who.editor.pasteRich(at(o), data)
          }
          if (rand() < 0.5) await sleep(Math.floor(rand() * 4))
          continue
        }
        if (mix === 'rich' && rand() < 0.35) {
          const y = rand()
          const name = who === a ? 'Ann' : 'Bob'
          steps.push(`${i} ${name} rich y=${y.toFixed(3)} ${p.pid}@${o}/${n} block ${bi}`)
          if (y < 0.3 && n > 1) {
            // a comment on (at most) three characters
            const range = who.editor.commentRange({ a: { pa, o: Math.max(0, Math.min(o, n - 3)) }, f: { pa, o: Math.min(n, Math.max(0, Math.min(o, n - 3)) + 3) } })
            const id = (who === a ? 'A' : 'B') + String(i).padStart(7, '0')
            if (range) {
              void who.client.call('comments.set', id, { id, author: { name }, time: '2026-12-01T10:00:00Z', text: `${name} ${i}` })
              who.editor.markComment(id, range)
            }
          } else if (y < 0.5) void who.editor.insertImages([new File([PNG], 'p.png', { type: 'image/png' })], at(o))
          else if (y < 0.75) {
            who.editor.input.lastSel = at(o)
            who.editor.toggleList(y < 0.62 ? 'bullet' : 'number')
          } else {
            who.editor.author = () => name
            who.editor.setTracking(!who.editor.tracking)
          }
          if (rand() < 0.5) await sleep(Math.floor(rand() * 4))
          continue
        }
        const x = MIXES[mix].map(rand())
        steps.push(`${i} ${who === a ? 'Ann' : 'Bob'} x=${x.toFixed(3)} ${p.pid}@${o}/${n} block ${bi}`)
        if (x < 0.45) opInsert(who.editor, at(o), who === a ? 'a' + i : 'B' + i)
        else if (x < 0.6 && n > 0) opDelete(who.editor, { a: { pa, o: Math.max(0, o - 2) }, f: { pa, o } })
        else if (x < 0.7) opEnter(who.editor, at(o))
        else if (x < 0.77 && bi > 0) opBackspace(who.editor, at(0))
        else if (x < 0.85 && n > 1) {
          who.editor.input.lastSel = { a: { pa, o: 0 }, f: { pa, o: Math.min(n, 3) } }
          who.editor.toggle('b')
        } else if (x < 0.87 && n > 1) {
          who.editor.input.lastSel = { a: { pa, o: 0 }, f: { pa, o: Math.min(n, 2) } }
          void who.editor.setLink('example.com/' + i)
        } else if (x < 0.89) {
          who.editor.input.lastSel = at(o)
          who.editor.insertTable(2, 2)
        } else if (x < 0.92) {
          // type into a table cell
          const ti = who.st.blocks.findIndex((b) => b.t === 'tbl')
          if (ti >= 0) {
            inCells++
            opInsert(who.editor, { a: { pa: `${ti}.0.0.0`, o: 0 }, f: { pa: `${ti}.0.0.0`, o: 0 } }, 'c' + i)
          }
        } else if (x < 0.96) who.editor.undo()
        else who.editor.redo()
        if (rand() < 0.5) await sleep(Math.floor(rand() * 4))
      }
      await settle([a.collab, b.collab])
      for (const x of [a, b]) expect(idsTwice(x.st.blocks)).toEqual([])
      // pid + text (the style id on a model paragraph is display state: compared on the saved files)
      const ta = text(a.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
      const tb = text(b.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
      // (something was typed and is still there; the mix that types in cells only may have undone it all: it did type)
      if (mix === 'cells') expect(inCells).toBeGreaterThan(0)
      else expect(ta.join('\n')).toMatch(/[aB]\d+/)
      if (ta.join('\n') !== tb.join('\n')) {
        console.log(`seed ${start} (${mix}): the copies differ. The last steps (x: insert < 0.45 < delete < 0.6 < Enter < 0.7 < join < 0.77 < bold < 0.85 < link < 0.87 < table < 0.89 < cell < 0.92 < undo < 0.96 < redo):`)
        console.log(steps.slice(-40).join('\n'))
        console.log("the room's last batches:")
        for (const bt of hub.rooms.get('d')!.log.slice(-16)) console.log(JSON.stringify(bt).slice(0, 800))
      }
      expect(ta).toEqual(tb)

      // the saved files are the same, byte for byte: a save is the document, not the edits that made it on one copy
      const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
      const differ = await savedDiff(sa, sb)
      if (differ) {
        console.log(`seed ${start} (${mix}): the saved files differ. ${differ}`)
        // the paragraphs whose runs differ in what is written of them (text, link, direct formatting, comments)
        const runsOf = (st: DocState) => flat(st.blocks).map((p) => `${p.pid}: ${p.runs.map((r) => said(r) + (r.t === 'text' && r.d ? JSON.stringify(r.d) : '')).join('|')}`)
        const [ma, mb] = [runsOf(a.st), runsOf(b.st)]
        for (let k = 0; k < Math.max(ma.length, mb.length); k++) if (ma[k] !== mb[k]) console.log(`  Ann ${ma[k]}\n  Bob ${mb[k]}`)
        console.log(steps.slice(-40).join('\n'))
      }
      if (differ && process.env.DEBUG_COLLAB) {
        // the room's log replayed in order by a new client, with no rebase: the copy that differs from it went wrong
        // (see docs/development.md)
        const c = await open(hub, 'Cid', () => 0)
        await settle([a.collab, b.collab, c.collab])
        const runsOf = (st: DocState) => flat(st.blocks).map((p) => `${p.pid}: ${p.runs.map(said).join('|')}`)
        const [ma, mb, mc] = [runsOf(a.st), runsOf(b.st), runsOf(c.st)]
        for (let k = 0; k < ma.length; k++) if (ma[k] !== mb[k]) console.log(`  replay ${mc[k] === ma[k] ? '= Ann' : mc[k] === mb[k] ? '= Bob' : 'neither'}: ${mc[k]}`)
        const brief = (op: any): string => {
          const txt = (runs: any[]) => runs.map(said).join('|')
          if (op.t === 'text') return `text p${op.pid} @${op.at} -${op.del} +"${txt(op.ins)}"`
          if (op.t === 'paras') return `paras ${op.before.join(',')} -> ${op.next.map((p: any) => `p${p.pid}"${txt(p.runs)}"`).join(' ')}`
          if (op.t === 'blocks') return `blocks ${JSON.stringify(op.before)} prev ${JSON.stringify(op.prev)} -> ${op.next.map((b: any) => (b.t === 'p' ? `p${b.pid}"${txt(b.runs)}"` : `tbl${b.tid ?? b.item}`)).join(' ')}`
          return `${op.t} ${JSON.stringify(op).slice(0, 120)}`
        }
        for (const bt of hub.rooms.get('d')!.log) if (bt.seq >= Number(process.env.DEBUG_FROM_SEQ ?? 0)) for (const op of bt.ops as any[]) console.log(`  seq ${bt.seq} site ${bt.site} base ${bt.base} ${brief(op).slice(0, 260)}`)
        c.client.destroy()
        c.collab.close()
      }
      expect(differ).toBeUndefined()
      // and so are their fingerprints (what the divergence check compares)
      const fingerprint = async (x: typeof a) => {
        while (x.editor.busy) await sleep(5)
        return x.client.call('collab.digest')
      }
      expect(await fingerprint(b)).toBe(await fingerprint(a))
      // and each copy's worker holds what its editor's model writes
      for (const x of [a, b]) expect(await outOfStep(x)).toEqual([])
      // and they show it the same (looks, styles, list markers are each copy's own conversion of what is written)
      const [va, vb] = [shown(a.st), shown(b.st)]
      const k = va.findIndex((x, i) => x !== vb[i])
      if (k >= 0) console.log(`seed ${start} (${mix}): shown differently\n  Ann ${va[k].slice(0, 600)}\n  Bob ${vb[k]?.slice(0, 600)}`)
      expect(vb).toEqual(va)
      // the room's history applied to the uploaded file with no view (a server's `compact`, the arbiter) is that document
      const server = await DocumentClient.open(Bun.file(S('sample.docx')) as unknown as Blob, { worker: false })
      await compact(server, { batches: hub.rooms.get('d')!.log })
      expect(await server.call('collab.digest')).toBe(await fingerprint(a))
      server.destroy()
      const ra = await load(sa)
      const rb = await load(sb)
      const strip = (xs: string[]) => xs.map((x) => x.split('|').slice(2).join('|'))
      const styled = (xs: string[]) => xs.map((x) => x.split('|').slice(1).join('|'))
      if (process.env.DEBUG_COLLAB) {
        const da = strip(text(ra.st.blocks))
        const ma = strip(ta)
        const db = strip(text(rb.st.blocks))
        const mb = strip(tb)
        for (let k = 0; k < Math.max(da.length, ma.length); k++) if (da[k] !== ma[k]) console.log('A saved≠model at', k, JSON.stringify(da[k]), JSON.stringify(ma[k]), ta[k])
        for (let k = 0; k < Math.max(db.length, mb.length); k++) if (db[k] !== mb[k]) console.log('B saved≠model at', k, JSON.stringify(db[k]), JSON.stringify(mb[k]), tb[k])
      }
      expect(styled(text(ra.st.blocks))).toEqual(styled(text(rb.st.blocks)))
      expect(strip(text(ra.st.blocks))).toEqual(strip(ta))

      // late joiner
      const c = await open(hub, 'Cid', () => 0)
      await settle([a.collab, b.collab, c.collab])
      expect(text(c.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))).toEqual(ta)
      for (const x of [a, b, c, ra, rb]) x.client.destroy()
      for (const x of [a, b, c]) x.collab.close()
    }, 30_000)
  }

  test('a built-in style the document lacks is created for every editor, late joiners included', async () => {
    const zip = await ZipArchive.open(new BlobSource(new Blob([await Bun.file(S('sample.docx')).arrayBuffer()])))
    const styles = (await zip.text('word/styles.xml')).replace(/<w:style [^>]*w:styleId="(Heading\d|Title|Subtitle)"[^>]*>[\s\S]*?<\/w:style>/g, '')
    const src = await rebuildZip(zip, new Map([['word/styles.xml', styles]]))
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 1, src)
    const b = await open(hub, 'Bob', () => 1, src)
    await settle([a.collab, b.collab])
    expect(a.editor.styles.some((s) => s.canon === 'h1')).toBe(false)
    const [p, bi] = editable(a.st).find(([x]) => runsText(x.runs as RRun[]).startsWith('This document shows'))!
    const at = { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }
    a.editor.input.lastSel = at
    // the style is added by a shared operation (every copy of the file gets it), then the paragraph takes it
    await a.editor.applyCanon('h1')
    opInsert(a.editor, at, 'A ')
    await settle([a.collab, b.collab])
    const c = await open(hub, 'Cid', () => 0, src)
    await settle([a.collab, b.collab, c.collab])
    for (const x of [a, b, c]) {
      const q = x.st.blocks.find((y) => y.t === 'p' && y.pid === p.pid) as Paragraph
      expect(runsText(q.runs as RRun[])).toStartWith('A This document shows')
      const saved = await load(await x.client.call('save'))
      const r = saved.st.blocks.find((y) => y.t === 'p' && runsText(y.runs as RRun[]).startsWith('A This document shows')) as Paragraph
      expect(r.sid).toBe('Heading1')
      expect(r.ps.outline).toBe(0)
      saved.client.destroy()
    }
    for (const x of [a, b, c]) x.client.destroy()
    for (const x of [a, b, c]) x.collab.close()
  })

  test('a paragraph edited again right after it was restyled shows the look of its style, also where the log is replayed', async () => {
    const sample = Bun.file(S('sample.docx')) as unknown as Blob
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 1, sample, 5)
    await settle([a.collab])
    const [p, bi] = editable(a.st).find(([x]) => runsText(x.runs as RRun[]).startsWith('This document shows'))!
    const at = { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }
    // typing before the engine answered the style change
    a.editor.setPara({ style: 'Heading2' }, {}, at)
    opInsert(a.editor, at, 'XY ')
    await settle([a.collab])
    // a newcomer replays both edits back to back
    const b = await open(hub, 'Bob', () => 0, sample, 5)
    await settle([a.collab, b.collab])
    await sleep(100)
    /** the look of every character of a paragraph (however its runs are cut) */
    const look = (q: Paragraph[]) => q.flatMap((x) => x.runs.flatMap((r) => (r.t === 'text' ? [...r.text].map((ch) => ch + JSON.stringify(Object.entries(r.s ?? {}).sort())) : [r.t])))
    const shown = (st: DocState) => look(st.blocks.filter((x): x is Paragraph => x.t === 'p' && x.pid === p.pid))
    // what the file says
    const saved = await load(await a.client.call('save'))
    const want = look(saved.st.blocks.filter((x): x is Paragraph => x.t === 'p' && runsText(x.runs as RRun[]).startsWith('XY This document shows')))
    expect(want.length).toBeGreaterThan(20)
    expect(want[0]).not.toBe(look([p])[0])
    expect(shown(a.st)).toEqual(want)
    expect(shown(b.st)).toEqual(want)
    for (const x of [a, b, saved]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('a paragraph one editor distributes (w:jc distribute) is distributed for the other, and in both files', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [p, bi] = editable(a.st)[1]
    const at = { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }
    a.editor.setPara({ align: 'distribute' }, { align: 'distribute' }, at)
    await settle([a.collab, b.collab])
    const align = (st: DocState) => (st.blocks.find((x) => x.t === 'p' && x.pid === p.pid) as Paragraph).ps.align
    expect([align(a.st), align(b.st)]).toEqual(['distribute', 'distribute'])
    for (const x of [a, b]) {
      const zip = await ZipArchive.open(new BlobSource(await x.client.call('save')))
      expect((await zip.text('word/document.xml')).match(/<w:jc w:val="distribute"\/>/g)).toHaveLength(1)
    }
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('a rebase puts back a paragraph that stood between two tables, which a pending join had taken away', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [title, intro] = editable(a.st).map(([p]) => p.pid!)
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    // a table follows the second paragraph
    b.editor.input.lastSel = at(b.st, intro, 0)
    b.editor.insertTable(1, 1)
    await settle([a.collab, b.collab])
    // offline, Ann joins the second paragraph to the first
    a.transport.drop()
    opBackspace(a.editor, at(a.st, intro, 0))
    // meanwhile Bob puts a table between the two, then splits the second one: two batches
    b.editor.input.lastSel = at(b.st, title, 0)
    b.editor.insertTable(1, 1)
    await settle([b.collab])
    opEnter(b.editor, at(b.st, intro, 5))
    await settle([b.collab])
    // Ann's join is replayed after the first batch (the paragraph, now apart, goes away on its own), then reverted for the second
    a.transport.connect()
    await settle([a.collab, b.collab])
    const strip = (xs: string[]) => xs.map((x) => x.split('|').slice(2).join('|'))
    const ta = text(a.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
    expect(ta).toEqual(text(b.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||')))
    // title, the first table's cell, the first half of the text (a table stands between the two paragraphs by now), what
    // Bob split off, the second table's cell
    expect(strip(ta).slice(0, 5)).toEqual(['Quarterly Report', '', 'This ', 'document shows bold, italic, underlined red and large text. Visit example.com.', ''])
    // the files say the same, in the same order
    const [ra, rb] = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    expect(strip(text(ra.st.blocks))).toEqual(strip(ta))
    expect(strip(text(rb.st.blocks))).toEqual(strip(ta))
    for (const x of [a, b, ra, rb]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('undo after typing in two paragraphs that had the same address in turn only takes back the last one', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [title, intro] = editable(a.st).map(([p]) => p.pid!)
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    opInsert(a.editor, at(a.st, intro, 0), 'x')
    await settle([a.collab, b.collab])
    // Bob splits the title: its second half now stands where the paragraph Ann typed in was
    opEnter(b.editor, at(b.st, title, 9))
    await settle([a.collab, b.collab])
    const half = (a.st.blocks[1] as Paragraph).pid!
    expect(half).not.toBe(intro)
    opInsert(a.editor, at(a.st, half, 0), 'y')
    a.editor.undo()
    await settle([a.collab, b.collab])
    const ta = text(a.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
    expect(ta.slice(0, 3)).toEqual([`${title}||Quarterly`, `${half}|| Report`, `${intro}||xThis document shows bold, italic, underlined red and large text. Visit example.com.`])
    expect(text(b.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))).toEqual(ta)
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('QA 3: undo and redo of typing keep what a collaborator typed in the same paragraph since', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [, intro] = editable(a.st).map(([p]) => p.pid!)
    const INTRO = 'This document shows bold, italic, underlined red and large text. Visit example.com.'
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    const both = () => [a, b].map((x) => runsText((x.st.blocks.find((p) => p.t === 'p' && p.pid === intro) as Paragraph).runs as RRun[]))
    // Ann at the start, then Bob at the end of the same paragraph
    opInsert(a.editor, at(a.st, intro, 0), 'ANN ')
    await settle([a.collab, b.collab])
    opInsert(b.editor, at(b.st, intro, 4 + INTRO.length), ' BOB')
    await settle([a.collab, b.collab])
    expect(both()).toEqual([`ANN ${INTRO} BOB`, `ANN ${INTRO} BOB`])
    // her undo takes back her word only
    a.editor.undo()
    await settle([a.collab, b.collab])
    expect(both()).toEqual([`${INTRO} BOB`, `${INTRO} BOB`])
    expect(a.editor.canRedo).toBe(true)
    // Bob goes on, before her word's place this time; her redo puts the word back where it was, his text kept
    opInsert(b.editor, at(b.st, intro, 0), '>> ')
    await settle([a.collab, b.collab])
    a.editor.redo()
    await settle([a.collab, b.collab])
    expect(both()).toEqual([`>> ANN ${INTRO} BOB`, `>> ANN ${INTRO} BOB`])
    a.editor.undo()
    await settle([a.collab, b.collab])
    expect(both()).toEqual([`>> ${INTRO} BOB`, `>> ${INTRO} BOB`])
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('QA 3: typing that goes on after a collaborator\'s edit is a step of its own; what they typed inside a word stays when the word is undone', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [, intro] = editable(a.st).map(([p]) => p.pid!)
    const INTRO = 'This document shows bold, italic, underlined red and large text. Visit example.com.'
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    const both = () => [a, b].map((x) => runsText((x.st.blocks.find((p) => p.t === 'p' && p.pid === intro) as Paragraph).runs as RRun[]))
    // Ann types, Bob's word arrives, Ann types on at once (within the time typing is one step)
    opInsert(a.editor, at(a.st, intro, 0), 'a', { label: 'type' })
    await settle([a.collab, b.collab])
    opInsert(b.editor, at(b.st, intro, 1 + INTRO.length), ' BOB')
    await settle([a.collab, b.collab])
    opInsert(a.editor, at(a.st, intro, 1), 'b', { label: 'type' })
    await settle([a.collab, b.collab])
    expect(both()).toEqual([`ab${INTRO} BOB`, `ab${INTRO} BOB`])
    a.editor.undo()
    await settle([a.collab, b.collab])
    expect(both()).toEqual([`a${INTRO} BOB`, `a${INTRO} BOB`])
    a.editor.undo()
    await settle([a.collab, b.collab])
    expect(both()).toEqual([`${INTRO} BOB`, `${INTRO} BOB`])
    // Ann's word, then Bob writes inside it: her undo takes back hers and leaves his
    opInsert(a.editor, at(a.st, intro, 0), 'WORD ')
    await settle([a.collab, b.collab])
    opInsert(b.editor, at(b.st, intro, 2), '--')
    await settle([a.collab, b.collab])
    a.editor.undo()
    await settle([a.collab, b.collab])
    expect(both()).toEqual([`--${INTRO} BOB`, `--${INTRO} BOB`])
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('QA 3: bold over a word keeps what a collaborator typed inside it meanwhile; so does deleting the word', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [title] = editable(a.st).map(([p]) => p.pid!)
    const pa = (st: DocState) => String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === title))
    const para = (x: typeof a) => x.st.blocks.find((p) => p.t === 'p' && p.pid === title) as Paragraph
    const both = () => [a, b].map((x) => runsText(para(x).runs as RRun[]))
    expect(both()[0]).toBe('Quarterly Report')
    // offline, Ann makes "Quarterly" bold; Bob's letters inside the word are sequenced first
    a.transport.drop()
    a.editor.input.lastSel = { a: { pa: pa(a.st), o: 0 }, f: { pa: pa(a.st), o: 9 } }
    a.editor.toggle('b')
    opInsert(b.editor, { a: { pa: pa(b.st), o: 4 }, f: { pa: pa(b.st), o: 4 } }, 'XY')
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    expect(both()).toEqual(['QuarXYterly Report', 'QuarXYterly Report'])
    for (const x of [a, b]) {
      const bold = (para(x).runs as RRun[]).filter((r) => r.t === 'text' && (r.s as { b?: boolean } | undefined)?.b).map((r) => r.text).join('')
      expect(bold.replace('XY', '')).toBe('Quarterly')
    }
    // offline, Ann deletes " Report"; Bob types inside it first: his letters stay, the rest of the word goes
    a.transport.drop()
    opDelete(a.editor, { a: { pa: pa(a.st), o: 11 }, f: { pa: pa(a.st), o: 18 } })
    opInsert(b.editor, { a: { pa: pa(b.st), o: 14 }, f: { pa: pa(b.st), o: 14 } }, 'ZZ')
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    expect(both()).toEqual(['QuarXYterlyZZ', 'QuarXYterlyZZ'])
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('QA 3: Enter in a paragraph keeps what a collaborator typed in it meanwhile, on the side of the split it was typed', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [title] = editable(a.st).map(([p]) => p.pid!)
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    const top = (x: typeof a, n: number) => text(x.st.blocks).slice(0, n).map((t) => t.split('|').slice(2).join('|'))
    // offline, Ann splits "Quarterly| Report"; Bob's letters on both sides of that place are sequenced first
    a.transport.drop()
    opEnter(a.editor, at(a.st, title, 9))
    opInsert(b.editor, at(b.st, title, 3), 'X')
    opInsert(b.editor, at(b.st, title, 13), 'Y')
    await settle([b.collab])
    expect(top(b, 1)).toEqual(['QuaXrterly ReYport'])
    a.transport.connect()
    await settle([a.collab, b.collab])
    expect(top(a, 2)).toEqual(['QuaXrterly', ' ReYport'])
    expect(top(b, 2)).toEqual(['QuaXrterly', ' ReYport'])
    // the other order: Bob, offline, types after the place Ann splits at; her Enter is sequenced first
    const second = (a.st.blocks[1] as Paragraph).pid!
    b.transport.drop()
    opInsert(b.editor, at(b.st, second, 8), '!')
    opInsert(b.editor, at(b.st, second, 1), '-')
    opEnter(a.editor, at(a.st, second, 3))
    await settle([a.collab])
    expect(top(a, 3)).toEqual(['QuaXrterly', ' Re', 'Yport'])
    b.transport.connect()
    await settle([a.collab, b.collab])
    expect(top(a, 3)).toEqual(['QuaXrterly', ' -Re', 'Yport!'])
    expect(top(b, 3)).toEqual(['QuaXrterly', ' -Re', 'Yport!'])
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('QA 3: a list or a join made of a paragraph keeps what a collaborator typed in it meanwhile', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [title, intro] = editable(a.st).map(([p]) => p.pid!)
    const INTRO = 'This document shows bold, italic, underlined red and large text. Visit example.com.'
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    const para = (x: typeof a, pid: number) => x.st.blocks.find((p) => p.t === 'p' && p.pid === pid) as Paragraph
    const top = (x: typeof a, n: number) => text(x.st.blocks).slice(0, n).map((t) => t.split('|').slice(2).join('|'))
    // offline, Ann makes the paragraph a list item; Bob's word in it is sequenced first
    a.transport.drop()
    a.editor.input.lastSel = at(a.st, intro, 0)
    a.editor.toggleList('bullet')
    opInsert(b.editor, at(b.st, intro, 5), 'NEW ')
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      expect(runsText(para(x, intro).runs as RRun[])).toBe(`This NEW ${INTRO.slice(5)}`)
      expect(para(x, intro).pd?.list ?? para(x, intro).lst).toBe('bullet')
    }
    // offline, Ann joins the paragraph to the title (Backspace at its start); Bob types at its end first
    a.transport.drop()
    opBackspace(a.editor, at(a.st, intro, 0))
    opBackspace(a.editor, at(a.st, intro, 0))
    opInsert(b.editor, at(b.st, intro, 4 + INTRO.length), ' END')
    opInsert(b.editor, at(b.st, title, 0), '> ')
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    expect(top(a, 1)).toEqual(top(b, 1))
    expect(top(a, 1)[0]).toBe(`> Quarterly ReportThis NEW ${INTRO.slice(5)} END`)
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('undoing a table insert does not bring back the paragraph before it, joined to another one meanwhile', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [, intro] = editable(a.st).map(([p]) => p.pid!)
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    b.editor.input.lastSel = at(b.st, intro, 0)
    b.editor.insertTable(1, 1)
    await settle([a.collab, b.collab])
    // offline, Bob takes his table back: an op that names the paragraph before the table
    b.transport.drop()
    b.editor.undo()
    // Ann's join is sequenced first
    opBackspace(a.editor, at(a.st, intro, 0))
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    const strip = (xs: string[]) => xs.map((x) => x.split('|').slice(2).join('|'))
    const ta = text(a.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
    expect(ta).toEqual(text(b.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||')))
    expect(strip(ta).slice(0, 2)).toEqual(['Quarterly ReportThis document shows bold, italic, underlined red and large text. Visit example.com.', '1. Highlights'])
    // what is on screen is what the files hold
    const [ra, rb] = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    expect(strip(text(ra.st.blocks))).toEqual(strip(ta))
    expect(strip(text(rb.st.blocks))).toEqual(strip(ta))
    for (const x of [a, b, ra, rb]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('a redo of a table insert whose undo a collaborator\'s table made a no-op does not put the table in twice', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [, intro] = editable(a.st).map(([p]) => p.pid!)
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    b.editor.input.lastSel = at(b.st, intro, 0)
    b.editor.insertTable(1, 1)
    await settle([a.collab, b.collab])
    // offline, Bob takes his table back
    b.transport.drop()
    b.editor.undo()
    // Ann's table goes between the paragraph and Bob's first: Bob's undo, sequenced after it, finds them apart and does nothing
    a.editor.input.lastSel = at(a.st, intro, 0)
    a.editor.insertTable(1, 1)
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    // Bob's table is still there: his redo has nothing to bring back
    b.editor.redo()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      const tids = x.st.blocks.flatMap((t) => (t.t === 'tbl' ? [t.tid] : []))
      expect(new Set(tids).size).toBe(tids.length)
    }
    const strip = (xs: string[]) => xs.map((x) => x.split('|').slice(2).join('|'))
    const ta = text(a.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
    expect(ta).toEqual(text(b.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||')))
    // what is on screen is what the files hold
    const [ra, rb] = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    expect(strip(text(ra.st.blocks))).toEqual(strip(ta))
    expect(strip(text(rb.st.blocks))).toEqual(strip(ta))
    for (const x of [a, b, ra, rb]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('undoing a table insert that added an empty paragraph after it, the paragraph before it joined away meanwhile: the files lose the empty paragraph too', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [, intro] = editable(a.st).map(([p]) => p.pid!)
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    // two tables after the second paragraph: the second insert, a table before a table, adds an empty paragraph between
    b.editor.input.lastSel = at(b.st, intro, 0)
    b.editor.insertTable(1, 1)
    await settle([a.collab, b.collab])
    b.editor.input.lastSel = at(b.st, intro, 0)
    b.editor.insertTable(1, 1)
    await settle([a.collab, b.collab])
    // offline, Bob takes the second table back; Ann's join of the paragraph before it is sequenced first: the undo
    // keeps no paragraph of what it replaces (the table and the empty paragraph go, nothing comes)
    b.transport.drop()
    b.editor.undo()
    opBackspace(a.editor, at(a.st, intro, 0))
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    const strip = (xs: string[]) => xs.map((x) => x.split('|').slice(2).join('|'))
    const ta = text(a.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
    expect(ta).toEqual(text(b.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||')))
    // the joined paragraph, then the first table's cell
    expect(strip(ta).slice(0, 3)).toEqual(['Quarterly ReportThis document shows bold, italic, underlined red and large text. Visit example.com.', '', '1. Highlights'])
    const [ra, rb] = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    expect(strip(text(ra.st.blocks))).toEqual(strip(ta))
    expect(strip(text(rb.st.blocks))).toEqual(strip(ta))
    for (const x of [a, b, ra, rb]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('typing in a cell of a table whose removal is still on its way, a table put before it: hers is gone for both, his stays', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [, intro] = editable(a.st).map(([p]) => p.pid!)
    const at = (st: DocState, pid: number, o: number) => {
      const pa = String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === pid))
      return { a: { pa, o }, f: { pa, o } }
    }
    a.editor.input.lastSel = at(a.st, intro, 0)
    a.editor.insertTable(1, 1)
    await settle([a.collab, b.collab])
    // offline, Ann takes her table back
    a.transport.drop()
    a.editor.undo()
    // meanwhile Bob types in its cell, then puts a table of his own before it: two batches. The second made her removal
    // a no-op once (the paragraph and her table are no longer side by side): her table came back, for one of them only
    const cell = `${b.st.blocks.findIndex((x) => x.t === 'tbl')}.0.0.0`
    opInsert(b.editor, { a: { pa: cell, o: 0 }, f: { pa: cell, o: 0 } }, 'Z')
    await settle([b.collab])
    b.editor.input.lastSel = at(b.st, intro, 0)
    b.editor.insertTable(1, 1)
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    const strip = (xs: string[]) => xs.map((x) => x.split('|').slice(2).join('|'))
    const ta = text(a.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
    expect(ta).toEqual(text(b.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||')))
    // the second paragraph, Bob's table, and what follows: what is typed in a cell goes with the table
    expect(strip(ta).slice(2, 5)).toEqual(['', '', '1. Highlights'])
    const [ra, rb] = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    expect(strip(text(ra.st.blocks))).toEqual(strip(ta))
    expect(strip(text(rb.st.blocks))).toEqual(strip(ta))
    for (const x of [a, b, ra, rb]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('a table pasted into the middle of a paragraph: the other editor has the two halves around it too; undo makes the paragraph whole for both', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [, intro] = editable(a.st).map(([p]) => p.pid!)
    const pa = String(a.st.blocks.findIndex((x) => x.t === 'p' && x.pid === intro))
    const clip = { files: [], getData: (t: string) => (t === 'text/html' ? '<table><tr><td>a1</td><td>b1</td></tr></table>' : '') } as unknown as DataTransfer
    const strip = (xs: string[]) => xs.map((x) => x.split('|').slice(2).join('|'))
    const both = () => [a, b].map((x) => text(x.st.blocks).map((y) => y.replace(/\|[^|]*\|/, '||')))
    const whole = strip(both()[0])
    const tables = (st: DocState) => st.blocks.filter((x) => x.t === 'tbl').length
    const had = tables(a.st)
    expect(a.editor.pasteRich({ a: { pa, o: 4 }, f: { pa, o: 4 } }, clip)).toBe(true)
    for (let i = 0; i < 500 && tables(a.st) === had; i++) await sleep(2)
    await settle([a.collab, b.collab])
    let [ta, tb] = both()
    expect(ta).toEqual(tb)
    // (the other editor kept the whole paragraph before the table, and had its second half again after it)
    expect(strip(tb).slice(1, 5)).toEqual(['This', 'a1', 'b1', ' document shows bold, italic, underlined red and large text. Visit example.com.'])
    let [ra, rb] = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    expect(strip(text(ra.st.blocks))).toEqual(strip(ta))
    expect(strip(text(rb.st.blocks))).toEqual(strip(ta))
    for (const x of [ra, rb]) x.client.destroy()
    a.editor.undo()
    await settle([a.collab, b.collab])
    ;[ta, tb] = both()
    expect(ta).toEqual(tb)
    expect(strip(ta)).toEqual(whole)
    ;[ra, rb] = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    expect(strip(text(ra.st.blocks))).toEqual(whole)
    expect(strip(text(rb.st.blocks))).toEqual(whole)
    for (const x of [a, b, ra, rb]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('a table pasted into a paragraph a collaborator typed in meanwhile: the paste is taken back whole for their edit, and both end up the same', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 0)
    const b = await open(hub, 'Bob', () => 0)
    await settle([a.collab, b.collab])
    const [, intro] = editable(a.st).map(([p]) => p.pid!)
    const where = (st: DocState) => String(st.blocks.findIndex((x) => x.t === 'p' && x.pid === intro))
    const clip = { files: [], getData: (t: string) => (t === 'text/html' ? '<table><tr><td>a1</td><td>b1</td></tr></table>' : '') } as unknown as DataTransfer
    const strip = (xs: string[]) => xs.map((x) => x.split('|').slice(2).join('|'))
    const tables = (st: DocState) => st.blocks.filter((x) => x.t === 'tbl').length
    const had = tables(a.st)
    // offline, Ann pastes a table into the paragraph; Bob's typing in its second half is sequenced first
    a.transport.drop()
    a.editor.pasteRich({ a: { pa: where(a.st), o: 4 }, f: { pa: where(a.st), o: 4 } }, clip)
    for (let i = 0; i < 500 && tables(a.st) === had; i++) await sleep(2)
    opInsert(b.editor, { a: { pa: where(b.st), o: 20 }, f: { pa: where(b.st), o: 20 } }, 'ZZ')
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    const ta = text(a.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||'))
    expect(ta).toEqual(text(b.st.blocks).map((x) => x.replace(/\|[^|]*\|/, '||')))
    // the paragraph is in two halves around the table, each once
    expect(strip(ta).slice(1, 5).join('|').replace('ZZ', '')).toBe('This|a1|b1| document shows bold, italic, underlined red and large text. Visit example.com.')
    const [ra, rb] = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    expect(strip(text(ra.st.blocks))).toEqual(strip(ta))
    expect(strip(text(rb.st.blocks))).toEqual(strip(ta))
    for (const x of [a, b, ra, rb]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('a style updated to match the selection: its paragraphs follow for everyone, in the files too, and undo takes it back', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 5)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const heads = (st: DocState) => st.blocks.filter((x): x is Paragraph => x.t === 'p' && x.sid === 'Heading1')
    const looks = (st: DocState) => heads(st).map((p) => p.runs.flatMap((r) => (r.t === 'text' ? [`${r.s.color} ${r.s.sz}`] : [])).join())
    /** the paragraphs take the look of their style a moment after the style changed */
    const shown = async (want: string) => {
      for (let i = 0; i < 200 && ![a, b].every((x) => looks(x.st).every((l) => l === want)); i++) await sleep(10)
      for (const x of [a, b]) expect(looks(x.st)).toEqual(heads(x.st).map(() => want))
    }
    const [first, second] = heads(a.st)
    const bi = a.st.blocks.indexOf(first)
    const all = { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: plen(first.runs as RRun[]) } }
    a.editor.input.lastSel = all
    a.editor.setColor('#c00000')
    a.editor.setSize(20)
    await settle([a.collab, b.collab])
    expect(looks(b.st)).toEqual(['#c00000 20', '#365f91 14', '#365f91 14'])

    // offline, Bob types into another heading: text that comes with the look the style had
    b.transport.drop()
    const bj = b.st.blocks.findIndex((x) => x.t === 'p' && x.pid === second.pid)
    opInsert(b.editor, { a: { pa: String(bj), o: 3 }, f: { pa: String(bj), o: 3 } }, 'late ')
    expect(await a.editor.updateStyle('Heading1')).toBe(true)
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    await shown('#c00000 20')
    expect(runsText((a.st.blocks.find((x) => x.t === 'p' && x.pid === second.pid) as Paragraph).runs as RRun[])).toContain('late ')
    // the paragraph picked leaves colour and size to the style now
    const picked = (st: DocState) => (st.blocks.find((x) => x.t === 'p' && x.pid === first.pid) as Paragraph).runs.find((r) => r.t === 'text') as { d?: object }
    for (const x of [a, b]) expect(picked(x.st).d).toMatchObject({ color: null, sz: null })
    // asking again changes nothing
    a.editor.input.lastSel = all
    expect(await a.editor.updateStyle('Heading1')).toBe(false)
    // who joins later replays the room: the same look
    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    for (let i = 0; i < 200 && looks(c.st).join() !== looks(a.st).join(); i++) await sleep(10)
    expect(looks(c.st)).toEqual(['#c00000 20', '#c00000 20', '#c00000 20'])
    expect(text(c.st.blocks)).toEqual(text(a.st.blocks))
    c.client.destroy()
    c.collab.close()

    // the files hold the style, and the paragraph without its own colour
    const saved = await Promise.all([a, b].map(async (x) => load(await x.client.call('save'))))
    for (const x of saved) expect(looks(x.st)).toEqual(['#c00000 20', '#c00000 20', '#c00000 20'])
    const xml = await (await ZipArchive.open(new BlobSource(await b.client.call('save')))).text('word/document.xml')
    expect(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*?1\. Highlights[\s\S]*?<\/w:p>/.exec(xml)![0]).not.toContain('C00000')

    // Ann takes it back: the style as it was, her paragraph with the colour and size she gave it
    a.editor.undo()
    await settle([a.collab, b.collab])
    for (let i = 0; i < 200 && looks(b.st).join() !== '#c00000 20,#365f91 14,#365f91 14'; i++) await sleep(10)
    for (const x of [a, b]) expect(looks(x.st)).toEqual(['#c00000 20', '#365f91 14', '#365f91 14'])
    for (const x of [a, b]) expect(picked(x.st).d).toEqual({ color: '#c00000', sz: 20 })
    a.editor.redo()
    await settle([a.collab, b.collab])
    await shown('#c00000 20')
    for (const x of [a, b, ...saved]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('a style updated from a paragraph of another style, in a table: the paragraph gets the style, what the table style adds stays out of it', async () => {
    const { client, st } = await load(Bun.file(S('sample.docx')) as unknown as Blob)
    const editor = new DocxEditor(client, st, () => {})
    const heads = () => st.blocks.filter((x): x is Paragraph => x.t === 'p' && x.sid === 'Heading2')
    const before = heads().length
    expect(before).toBeGreaterThan(0)
    const ti = st.blocks.findIndex((x) => x.t === 'tbl')
    const cell = () => (st.blocks[ti] as Extract<Block, { t: 'tbl' }>).rows[0].cells[0].blocks[0] as Paragraph
    const italic = (p: Paragraph) => p.runs.every((r) => r.t !== 'text' || r.s.i === true)
    // the table style packs its paragraphs: no space after, single line spacing — the document's paragraphs have both
    const body = st.blocks.find((x): x is Paragraph => x.t === 'p' && x.sid === 'Normal')!
    expect([cell().sid, cell().ps.after, cell().ps.line]).toEqual(['Normal', 0, 1])
    expect([body.ps.after, body.ps.line]).toEqual([10, 1.15])
    const pa = `${ti}.0.0.0`
    editor.input.lastSel = { a: { pa, o: 0 }, f: { pa, o: plen(cell().runs as RRun[]) } }
    editor.toggle('i')
    expect(await editor.updateStyle('@h2')).toBe(true)
    for (let i = 0; i < 200 && !(heads().every(italic) && cell().sid === 'Heading2'); i++) await sleep(10)
    // the headings take the look the cell's text has outside a table: italic, the document's own spacing
    expect(heads().length).toBe(before)
    for (const p of heads()) expect([italic(p), p.ps.after, p.ps.line, p.ps.outline]).toEqual([true, 10, 1.15, 1])
    // the cell is a heading now, and looks as it did
    expect([cell().sid, italic(cell()), cell().ps.after, cell().ps.line]).toEqual(['Heading2', true, 0, 1])
    const saved = await load(await client.call('save'))
    const again = (saved.st.blocks[ti] as Extract<Block, { t: 'tbl' }>).rows[0].cells[0].blocks[0] as Paragraph
    expect([again.sid, italic(again), again.ps.after, again.ps.line]).toEqual(['Heading2', true, 0, 1])
    for (const x of [client, saved.client]) x.destroy()
  })

  test('text typed while the operation adding a missing style is on its way is kept for everyone', async () => {
    const zip = await ZipArchive.open(new BlobSource(new Blob([await Bun.file(S('sample.docx')).arrayBuffer()])))
    const styles = (await zip.text('word/styles.xml')).replace(/<w:style [^>]*w:styleId="(Heading\d|Title|Subtitle)"[^>]*>[\s\S]*?<\/w:style>/g, '')
    const src = await rebuildZip(zip, new Map([['word/styles.xml', styles]]))
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 5, src)
    const b = await open(hub, 'Bob', () => 5, src)
    await settle([a.collab, b.collab])
    const [p, bi] = editable(a.st).find(([x]) => runsText(x.runs as RRun[]).startsWith('This document shows'))!
    const at = { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }
    a.editor.input.lastSel = at
    // the style is added by an operation the hub orders first; the paragraph takes the style once it is there
    const styled = a.editor.applyCanon('h1')
    await a.collab.session.idle()
    opInsert(a.editor, at, 'typed meanwhile ')
    await styled
    await settle([a.collab, b.collab])
    const c = await open(hub, 'Cid', () => 0, src)
    await settle([a.collab, b.collab, c.collab])
    for (const x of [a, b, c]) {
      const q = x.st.blocks.find((y) => y.t === 'p' && y.pid === p.pid) as Paragraph
      expect(runsText(q.runs as RRun[])).toStartWith('typed meanwhile This document shows')
      expect(q.sid).toBe('Heading1')
    }
    const saved = await load(await b.client.call('save'))
    const r = saved.st.blocks.find((y) => y.t === 'p' && runsText(y.runs as RRun[]).startsWith('typed meanwhile This document shows')) as Paragraph
    expect(r.sid).toBe('Heading1')
    for (const x of [a, b, c, saved]) x.client.destroy()
    for (const x of [a, b, c]) x.collab.close()
  })
})

describe('collab docx table formatting', () => {
  test('merged cells, fill, borders and column widths reach the other editor and its saved file', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const ti = a.st.blocks.findIndex((x) => x.t === 'tbl')
    a.editor.input.lastSel = { a: { pa: `${ti}.1.0.0`, o: 0 }, f: { pa: `${ti}.1.2.0`, o: 0 } }
    expect(a.editor.mergeCells()).toBe(true)
    await settle([a.collab, b.collab])
    a.editor.input.lastSel = { a: { pa: `${ti}.2.0.0`, o: 0 }, f: { pa: `${ti}.2.1.0`, o: 0 } }
    a.editor.setCellShade('#ffcc00')
    a.editor.setCellBorders('outer', '1.5pt solid #ff0000')
    await settle([a.collab, b.collab])
    const ta = a.st.blocks[ti] as import('../src/core/docx/types').Table
    b.editor.setColumnWidths(ti, ta.cols.map((w, i) => (i === 0 ? w + 30 : i === 1 ? w - 30 : w)))
    await settle([a.collab, b.collab])

    for (const who of [a, b]) {
      const t = who.st.blocks[ti] as import('../src/core/docx/types').Table
      expect(t.rows[1].cells[0].colSpan).toBe(3)
      expect(t.rows[2].cells.slice(0, 2).map((c) => c.shd)).toEqual(['#ffcc00', '#ffcc00'])
      expect(t.rows[2].cells[0].borders.l).toBe('1.5pt solid #ff0000')
      expect(t.cols[0]).toBeCloseTo(ta.cols[0] + 30, 1)
    }
    const saved = await load((await b.client.call('save')) as Blob)
    const t = saved.st.blocks.find((x) => x.t === 'tbl') as import('../src/core/docx/types').Table
    expect(t.rows[1].cells[0].colSpan).toBe(3)
    expect(t.rows[2].cells[1].shd).toBe('#ffcc00')
    expect(t.rows[2].cells[1].borders.r).toBe('1.5pt solid #ff0000')
    for (const x of [a, b, saved]) x.client.destroy()
  })
})

describe('collab docx page setup', () => {
  test('another paper size leaves a landscape section landscape in every copy and for a late joiner (#758)', async () => {
    const hub = new CollabHub()
    const src = await bareDocx(para('tall', '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>') + para('wide', '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>') + para('end'), { sectPr: '<w:pgSz w:w="11906" w:h="16838"/>' })
    const a = await open(hub, 'Ann', () => 3, src)
    const b = await open(hub, 'Bob', () => 5, src)
    await settle([a.collab, b.collab])
    const sizes = async (x: typeof a) => [...(await (await ZipArchive.open(new BlobSource(await x.client.call('save')))).text('word/document.xml')).matchAll(/<w:pgSz w:w="(\d+)" w:h="(\d+)"/g)].map((m) => `${m[1]}x${m[2]}`)
    await a.editor.setPage({ w: 612, h: 792 })
    await settle([a.collab, b.collab])
    const c = await open(hub, 'Cid', () => 0, src)
    await settle([a.collab, b.collab, c.collab])
    for (const x of [a, b, c]) expect(await sizes(x)).toEqual(['12240x15840', '15840x12240', '12240x15840'])
    a.editor.undo()
    await settle([a.collab, b.collab, c.collab])
    for (const x of [a, b, c]) expect(await sizes(x)).toEqual(['11906x16838', '16838x11906', '11906x16838'])
    for (const x of [a, b, c]) x.client.destroy()
  })

  test('a page setup change reaches the other editor, its file and a late joiner; undo goes back for everyone', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const seen: number[] = []
    b.editor.onPage = (p) => seen.push(p.w)
    await a.editor.setPage({ w: 841.9, h: 595.3, cols: 2 })
    await settle([a.collab, b.collab])
    expect(seen.at(-1)).toBeCloseTo(841.9, 1)
    const saved = (await b.client.call('save')) as Blob
    const re = await DocumentClient.open(saved, { worker: false })
    const meta = await new Promise<any>((r) => {
      re.on('docx:meta', (m) => m.final && r(m))
      void re.call('docx.start')
    })
    expect(meta.page.cols).toBe(2)
    expect(meta.page.w).toBeCloseTo(841.9, 1)

    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    expect(c.editor.pageNow?.cols).toBe(2)

    a.editor.undo()
    await settle([a.collab, b.collab, c.collab])
    expect(seen.at(-1)).toBe(612)
    for (const x of [a, b, c]) x.client.destroy()
    re.destroy()
  })
})

describe('collab docx headers / footers', () => {
  test('a footer change reaches the other editor, a late joiner and the saved file; undo goes back', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const seen: string[] = []
    const line = (r: { headers: { footer?: Block[] } }) => {
      const p = r.headers.footer?.[0]
      return p?.t === 'p' ? p.runs.map((x) => (x.t === 'text' ? x.text : x.t === 'field' ? `{${x.kind}}` : '')).join('') : ''
    }
    b.editor.onHF = (r) => seen.push(line(r))
    await a.editor.setHeaderFooter({ parts: { footer: [{ text: 'Trang {PAGE}', align: 'center' }] } })
    await settle([a.collab, b.collab])
    expect(seen.at(-1)).toBe('Trang {PAGE}')
    const c = await open(hub, 'Cid', () => 0)
    await settle([a.collab, b.collab, c.collab])
    expect(c.editor.hfNow && line(c.editor.hfNow)).toBe('Trang {PAGE}')
    a.editor.undo()
    await settle([a.collab, b.collab, c.collab])
    expect(seen.at(-1)).not.toBe('Trang {PAGE}')
    for (const x of [a, b, c]) x.client.destroy()
  })
})

describe('collab docx header lines (#184)', () => {
  test('two copies that change a line of one header, at once and undone, and a late joiner save the same part', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const part = async (x: typeof a) => {
      const zip = await ZipArchive.open(new BlobSource((await x.client.call('save')) as Blob))
      return Promise.all(zip.list().map((e) => e.name).filter((n) => /word\/(header|footer)\d*\.xml$/.test(n)).sort().map((n) => zip.text(n)))
    }
    const same = async (...all: (typeof a)[]) => {
      await settle(all.map((x) => x.collab))
      const [first, ...rest] = await Promise.all(all.map(part))
      for (const r of rest) expect(r).toEqual(first)
      return first.join('')
    }
    await a.editor.setHeaderFooter({ parts: { header: [{ text: 'ACME draft', align: 'center', b: true }, { text: 'Internal only', align: 'right' }] } })
    await same(a, b)
    await Promise.all([
      a.editor.setHeaderFooter({ parts: { header: [{ text: 'ACME drafts' }, { text: 'Internal only' }] } }),
      b.editor.setHeaderFooter({ parts: { header: [{ text: 'ACME draft', sz: 9 }, { text: 'Internal only {PAGE}', sz: 9 }] } }),
    ])
    const xml = await same(a, b)
    expect(xml).toContain('Internal only')
    expect(xml.match(/<w:b\/>/g)!.length).toBeGreaterThan(0)
    a.editor.undo()
    const c = await open(hub, 'Cid', () => 0)
    await same(a, b, c)
    for (const x of [a, b, c]) x.client.destroy()
  })
})

describe('collab docx tracked changes', () => {
  test('suggestions typed by one editor arrive marked, with their author; accepting them reaches everyone', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    a.editor.author = () => 'Ann'
    a.editor.setTracking(true)
    const pi = a.st.blocks.findIndex((x) => x.t === 'p' && runsText(x.runs as RRun[]).startsWith('Hire the platform team'))
    const pa = String(pi)
    const end = 'Hire the platform team'.length
    // typed a letter at a time: Ann's copy writes the paragraph at each, Bob's may get them together
    for (const [k, ch] of [...' soon'].entries()) opInsert(a.editor, { a: { pa, o: end + k }, f: { pa, o: end + k } }, ch)
    a.editor.input.lastSel = { a: { pa, o: 4 }, f: { pa, o: 4 } }
    opBackspace(a.editor, { a: { pa, o: 4 }, f: { pa, o: 4 } })
    await settle([a.collab, b.collab])
    const marks = (st: DocState) =>
      (st.blocks[pi] as Paragraph).runs.filter((r) => r.t === 'text' && r.tc).map((r) => `${(r as any).tc.k}:${(r as any).text}:${(r as any).tc.author}`)
    expect(marks(b.st)).toEqual(['del:e:Ann', 'ins: soon:Ann'])
    expect(b.editor.changeCount()).toBe(2)
    // the files are the same: a suggestion is numbered in the file by where it stands, not by how often it was written
    const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
    expect(await savedDiff(sa, sb)).toBeUndefined()
    b.editor.review(true, true)
    await settle([a.collab, b.collab])
    expect(runsText((a.st.blocks[pi] as Paragraph).runs as RRun[])).toBe('Hir the platform team soon')
    expect(a.editor.changeCount()).toBe(0)
    for (const x of [a, b]) x.client.destroy()
  })
})

describe('collab docx: what each copy shows', () => {
  test('a paragraph joined to the title shows the title’s look, on the copy that joined it and on the other', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const title = a.st.blocks[0] as Paragraph
    expect(title.sid).toBe('Title')
    const look = (st: DocState) => canon((st.blocks[0] as Paragraph).runs.filter((r) => r.t === 'text').map((r) => r.s))
    // Bob joins the paragraph after the title to it: its text came with the look of its own style
    opBackspace(b.editor, { a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } })
    await settle([a.collab, b.collab])
    for (const x of [a, b]) while (x.editor.busy) await sleep(5)
    for (const x of [a, b]) {
      // the plain text joined looks as the title's own plain text does
      const p = x.st.blocks[0] as Paragraph
      const chars = p.runs.flatMap((r) => (r.t === 'text' ? [...r.text].map(() => canon(r.s)) : ['']))
      const text = runsText(p.runs as RRun[])
      expect(text.startsWith('Quarterly ReportThis document')).toBe(true)
      expect(chars[text.indexOf('This document')]).toBe(chars[0])
    }
    expect(look(b.st)).toBe(look(a.st))
    expect(shown(b.st)).toEqual(shown(a.st))
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })
})

describe('collab docx: a paragraph a page break cuts', () => {
  test('text typed after the page break: the other editor and both files keep the break', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    // the paragraph holding only a page break is two parts of one paragraph: the second one starts with the break
    const bi = a.st.blocks.findIndex((x) => x.t === 'p' && x.pb && x.pid !== undefined)
    expect(bi).toBeGreaterThan(0)
    const pid = (a.st.blocks[bi] as Paragraph).pid
    opInsert(a.editor, { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }, 'after the break')
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      const parts = x.st.blocks.filter((y): y is Paragraph => y.t === 'p' && y.pid === pid)
      expect(parts.map((y) => [!!y.pb, runsText(y.runs as RRun[])])).toEqual([[false, ''], [true, 'after the break']])
    }
    const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
    expect(await savedDiff(sa, sb)).toBeUndefined()
    expect((await partsOf(sb)).get('word/document.xml')).toContain('<w:br w:type="page"/></w:r><w:r><w:t xml:space="preserve">after the break')
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  /** the parts of each paragraph a page break cuts stand together, and the worker writes the paragraphs in that order */
  async function whole(x: Awaited<ReturnType<typeof open>>) {
    const seen = new Set<number>()
    let last: number | undefined
    for (const b of x.st.blocks) {
      if (b.t !== 'p' || b.pid === undefined) continue
      // (a pid met again, not right after its last part: another paragraph came between the parts)
      if (b.pid !== last) expect(seen.has(b.pid)).toBe(false)
      seen.add(b.pid)
      last = b.pid
    }
    expect(await outOfStep(x)).toEqual([])
    const { bodyOrder } = await import('../src/core/docx/writer')
    const order = bodyOrder((x.client as unknown as { engine: { docx: DocxDocument } }).engine.docx).filter((pid) => seen.has(pid))
    expect(order).toEqual([...seen].filter((pid) => order.includes(pid)))
  }

  test('the paragraph holding only a page break, joined to the one before while the other editor presses Enter at its start: its parts stay together', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const bi = a.st.blocks.findIndex((x) => x.t === 'p' && x.pb && x.pid !== undefined) - 1
    // Bob, offline, joins it to the paragraph before (its break goes there); Ann presses Enter at its start, sequenced
    // first. Bob's join is put back and done again over it: put back, the break's part had the id it took
    b.transport.drop()
    opBackspace(b.editor, { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } })
    opEnter(a.editor, { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } })
    await settle([a.collab])
    b.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) await whole(x)
    expect(shown(b.st)).toEqual(shown(a.st))
    const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
    expect(await savedDiff(sa, sb)).toBeUndefined()
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })

  test('lines pasted at its start while the other editor joins it away: the line that takes its break is in both files', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const bi = a.st.blocks.findIndex((x) => x.t === 'p' && x.pb && x.pid !== undefined) - 1
    // Ann, offline, pastes two lines at its start: the second takes the break. Bob's join is sequenced first: Ann's
    // new paragraph (two parts) comes after the paragraph the join made, as a change of blocks
    a.transport.drop()
    const html = '<p>pasted line</p><p>after it</p>'
    a.editor.pasteRich({ a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } }, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
    opBackspace(b.editor, { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } })
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      await whole(x)
      expect(x.st.blocks.some((y) => y.t === 'p' && runsText(y.runs as RRun[]) === 'after it')).toBe(true)
    }
    const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
    expect(await savedDiff(sa, sb)).toBeUndefined()
    // (written whole: the worker had the paragraph twice, its text given by its first part, then its break's empty one)
    expect((await partsOf(sb)).get('word/document.xml')).toContain('>after it<')
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })
})

describe('collab docx: undo of a paste that brought a table', () => {
  test('the text pasted into the paragraph, back by the undo, has the look the other copy gives it', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    // at the end of the title: its own text, the table and the line after it come as a change of blocks
    const bi = a.st.blocks.findIndex((x) => x.t === 'p' && x.sid === 'Title')
    const n = plen((a.st.blocks[bi] as Paragraph).runs as RRun[])
    const html = '<p><b>p48</b> pasted</p><table><tr><td>t48</td><td>u</td></tr></table><p>after 48</p>'
    a.editor.pasteRich({ a: { pa: String(bi), o: n }, f: { pa: String(bi), o: n } }, { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
    await settle([a.collab, b.collab])
    for (let k = 0; k < 2; k++) {
      // (the step of blocks put back the title as the step held it: the runs as the clipboard gave them, never
      // converted, where Bob's copy converted what the undo brought)
      a.editor.undo()
      await settle([a.collab, b.collab])
      expect(shown(a.st)).toEqual(shown(b.st))
    }
    for (let k = 0; k < 2; k++) {
      a.editor.redo()
      await settle([a.collab, b.collab])
      expect(shown(a.st)).toEqual(shown(b.st))
    }
    const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
    expect(await savedDiff(sa, sb)).toBeUndefined()
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })
})

describe('collab docx: a paragraph split while another editor joins it away', () => {
  test('a line typed after Enter at the end of a paragraph, while the other editor joins that paragraph to the one before: the line stays for both', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    // (two paragraphs of text: Backspace at the start of a list item would take its bullet away, not join it)
    const bi = a.st.blocks.findIndex((x) => x.t === 'p' && runsText(x.runs as RRun[]).startsWith('Dolor ut aliquip'))
    expect(runsText((a.st.blocks[bi - 1] as Paragraph).runs as RRun[])).toStartWith('Enim do nostrud')
    const n = plen((a.st.blocks[bi] as Paragraph).runs as RRun[])
    // Ann, offline: Enter at the end of the paragraph, then a line in the new one
    a.transport.drop()
    opEnter(a.editor, { a: { pa: String(bi), o: n }, f: { pa: String(bi), o: n } })
    opInsert(a.editor, { a: { pa: String(bi + 1), o: 0 }, f: { pa: String(bi + 1), o: 0 } }, 'A new line')
    // Bob joins that paragraph to the one before: his change is sequenced first
    opBackspace(b.editor, { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 0 } })
    await settle([b.collab])
    a.transport.connect()
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      const texts = x.st.blocks.flatMap((y) => (y.t === 'p' ? [runsText(y.runs as RRun[])] : []))
      expect(texts).toContain('A new line')
      // Bob's join holds, the line comes after the paragraph it made
      const k = texts.findIndex((t) => t.startsWith('Enim do nostrud') && t.includes('Dolor ut aliquip'))
      expect(k).toBeGreaterThanOrEqual(0)
      expect(texts[k + 1]).toBe('A new line')
    }
    const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
    expect(await savedDiff(sa, sb)).toBeUndefined()
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })
})

describe('collab docx links', () => {
  test('a link one editor made, given another address by the other: both have the new one, in the files too', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const [p, bi] = editable(a.st).find(([x]) => runsText(x.runs as RRun[]).startsWith('This document shows'))!
    const sel = { a: { pa: String(bi), o: 0 }, f: { pa: String(bi), o: 4 } }
    const linkOf = (st: DocState) => (st.blocks.find((x) => x.t === 'p' && x.pid === p.pid) as Paragraph).runs.find((r) => r.t === 'text')!
    await a.editor.setLink('example.com/one', sel)
    await settle([a.collab, b.collab])
    expect(linkOf(b.st)).toMatchObject({ text: 'This', href: 'https://example.com/one' })
    // Bob gives the same text another address: his runs of it came with Ann's link
    await b.editor.setLink('example.com/two', sel)
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect(linkOf(x.st)).toMatchObject({ text: 'This', href: 'https://example.com/two', lk: linkOf(a.st).lk })
    const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
    expect(await savedDiff(sa, sb)).toBeUndefined()
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })
})

describe('collab docx links typed without a scheme', () => {
  test('a mail address and a place in the document (#407): the same link in both copies, in the files too', async () => {
    const hub = new CollabHub()
    const a = await open(hub, 'Ann', () => 3)
    const b = await open(hub, 'Bob', () => 5)
    await settle([a.collab, b.collab])
    const [p, bi] = editable(a.st).find(([x]) => runsText(x.runs as RRun[]).startsWith('This document shows'))!
    const at = (o: number, f: number) => ({ a: { pa: String(bi), o }, f: { pa: String(bi), o: f } })
    await Promise.all([a.editor.setLink('name@example.org', at(0, 4)), b.editor.setLink('#top', at(5, 13))])
    await settle([a.collab, b.collab])
    await a.editor.setLink('#top', at(14, 19))
    await settle([a.collab, b.collab])
    for (const x of [a, b]) {
      const runs = (x.st.blocks.find((q) => q.t === 'p' && q.pid === p.pid) as Paragraph).runs
      expect(runs.flatMap((r) => (r.t === 'text' && r.href ? [[r.text, r.href]] : [])).slice(0, 3)).toEqual([['This', 'mailto:name@example.org'], ['document', '#top'], ['shows', '#top']])
    }
    const [sa, sb] = await Promise.all([a.client.call('save'), b.client.call('save')])
    expect(await savedDiff(sa, sb)).toBeUndefined()
    for (const x of [a, b]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })
})

describe('collab docx comments', () => {
  test('the text a comment range starts with, deleted by one editor (the paragraphs after it never sent): both files have the range where its text is now, alike; undone, the file\'s marks', async () => {
    const hub = new CollabHub()
    const src = await wordDocx()
    const a = await open(hub, 'Ann', () => 3, src)
    const b = await open(hub, 'Bob', () => 5, src)
    await settle([a.collab, b.collab])
    // "world" ends the first paragraph: the range of the thread spanning two paragraphs starts there
    const SPAN = '1A2B3C04'
    const covered = (blocks: Block[]) =>
      blocks.flatMap((p) => (p.t === 'p' ? [p.runs.filter((r) => r.t === 'text' && r.cm?.includes(SPAN)).map((r) => (r as { text: string }).text).join('')] : [])).filter(Boolean)
    expect(covered(a.st.blocks)).toEqual(['world', 'Second'])
    const o = runsText((a.st.blocks[0] as Paragraph).runs as RRun[]).indexOf('world')
    a.editor.input.lastSel = { a: { pa: '0', o }, f: { pa: '0', o: o + 5 } }
    opDelete(a.editor, { a: { pa: '0', o }, f: { pa: '0', o: o + 5 } })
    await settle([a.collab, b.collab])
    const saves = async () => {
      const blobs = await Promise.all([a, b].map((x) => x.client.call('save') as Promise<Blob>))
      return { blobs, xml: await Promise.all(blobs.map(async (x) => (await ZipArchive.open(new BlobSource(x))).text('word/document.xml'))) }
    }
    const cut = await saves()
    expect(cut.xml[1]).toBe(cut.xml[0])
    const re = await load(cut.blobs[0])
    expect(covered(re.st.blocks)).toEqual(['Second'])
    // Ann takes it back: Bob gets it as an edit, Ann as her paragraph as it was read; the files are the file's again
    a.editor.undo()
    await settle([a.collab, b.collab])
    const back = await saves()
    expect(back.xml[1]).toBe(back.xml[0])
    expect(covered((await load(back.blobs[1])).st.blocks)).toEqual(['world', 'Second'])
    for (const x of [a, b, re]) x.client.destroy()
    for (const x of [a, b]) x.collab.close()
  })
})
