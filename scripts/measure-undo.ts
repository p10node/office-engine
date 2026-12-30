/**
 * Measures undo and redo in a shared DOCX (#477): random edits, undos and redos of two and three people, in turn and at
 * the same moment. What is right is worked out here, by a list of the characters each step put in and took out, never by
 * the code measured: a character is there when the step that put it in counts and no step that took it out does. A place
 * typed at is after what its author saw before it and before what they saw after it; any order is right among the rest.
 * It can count too many as wrong: which of two equal characters (most often two paragraph
 * ends) an edit took is read off the text, and where it reads the other one a right undo or redo later looks wrong. So look
 * at each one it counts (LOG=1).
 *
 *   bun scripts/measure-undo.ts <checkout> <cases> [seed]      e.g. . 2000 1
 *   bun scripts/measure-undo.ts <checkout> one '<case>'        a line of LOG=1
 */
import { resolve } from 'node:path'
const [root, count, arg = '1'] = [resolve(process.argv[2]), process.argv[3], process.argv[4]]
const from = (p: string) => import(root + p)
const { startCollab } = await from('/src/collab/index.ts')
const { registerHost } = await from('/src/collab/hosts.ts')
const { CollabHub } = await from('/src/collab/hub.ts')
const { MemoryTransport } = await from('/src/collab/transport.ts')
const { DocumentClient } = await from('/src/core/worker/client.ts')
const { DocxEditor } = await from('/src/react/docx/DocxEditor.ts')
const { opBackspace, opDelete, opEnter, opInsert, opInsertRuns } = await from('/src/react/edit/input.ts')
const { bareDocx, para } = await from('/test/docx-builder.ts')

type Kind = 'type' | 'del' | 'over' | 'back' | 'enter' | 'lines'
/** `sync`: everyone has it before the next one */
type Event = { who: number; do: Kind | 'undo' | 'redo'; x?: number; y?: number; sync: boolean }
interface Case { doc: string; people: number; events: Event[] }
interface El { c: string; by?: number; gone: number[]; after: El[] }

const TBL = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>#</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
const PB = '</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>'
const cut = (t: string) => (t.includes('^') ? `<w:p><w:r><w:t>${t.replace('^', PB)}</w:t></w:r></w:p>` : para(t))
const make = (doc: string): Promise<Blob> => bareDocx(doc.split('T').map((s) => s.split('|').map((t) => cut(t)).join('')).join(TBL))
const txt = (p: any) => p.runs.map((r: any) => (r.t === 'text' ? r.text : '')).join('')
const said = (blocks: any[]) => blocks.map((b, i) => (b.t !== 'p' ? 'T' : (i && blocks[i - 1].t === 'p' ? (blocks[i - 1].pid === b.pid ? '^' : '|') : '') + txt(b))).join('')
const at = (a: [number, number], b = a): any => ({ a: { pa: String(a[0]), o: a[1] }, f: { pa: String(b[0]), o: b[1] } })
const tick = () => new Promise<void>((r) => setImmediate(r))
async function load(src: Blob): Promise<any> {
  const client = await DocumentClient.open(src, { worker: false })
  const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b: any) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
async function quiet(cs: any[]) {
  for (const end = Date.now() + 8000; Date.now() < end; await tick()) {
    if (cs.some((c) => c.collab.pending || c.collab.status !== 'live' || c.ed.busy) || new Set(cs.map((c) => c.collab.session.rev)).size > 1) continue
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    await tick()
    if (cs.every((c) => !c.collab.pending && !c.ed.busy)) return
  }
  throw new Error('no settle')
}
/** the block and offset of place `g` of a document's text */
function place(blocks: any[], g: number): [number, number] {
  for (const [i, b] of blocks.entries()) {
    if (b.t === 'p') {
      if (g <= txt(b).length) return [i, g]
      g -= txt(b).length
    }
    if (blocks[i + 1]?.t === 'p' && b.t === 'p') g--
    else if (b.t !== 'p') g--
  }
  throw new Error('no place')
}
/** whether `t` is the elements of `els`, each after those it has to be after */
function reads(t: string, els: El[], all: El[]): boolean {
  if (t.length !== els.length) return false
  const before = new Map<El, Set<El>>()
  const up = (e: El): Set<El> => {
    let s = before.get(e)
    if (!s) {
      before.set(e, (s = new Set()))
      for (const x of e.after) s.add(x), up(x).forEach((y) => s!.add(y))
    }
    return s
  }
  all.forEach(up)
  const there = new Set(els)
  const failed = new Set<string>()
  const go = (i: number, left: El[]): boolean => {
    if (!left.length) return true
    const key = left.map((e) => all.indexOf(e)).join()
    if (failed.has(key)) return false
    const rest = new Set(left)
    for (const e of left) if (e.c === t[i] && ![...up(e)].some((x) => there.has(x) && rest.has(x)) && go(i + 1, left.filter((x) => x !== e))) return true
    failed.add(key)
    return false
  }
  return go(0, els)
}
type Verdict = 'right' | 'left' | 'wrong' | 'apart' | 'file' | 'error'
interface Judged { kind: string; mode: string; v: Verdict; why?: string }

async function run(k: Case, file: boolean): Promise<{ steps: Judged[]; merge?: string }> {
  const hub = new CollabHub()
  const src = await make(k.doc)
  const cs = await Promise.all(Array.from({ length: k.people }, async (_, i) => {
    const x = await load(src)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name: 'ABC'[i] } }) }
  }))
  const steps: Judged[] = []
  const text = (c: any) => said(c.st.blocks)
  try {
    await quiet(cs)
    const all: El[] = []
    for (const c of k.doc) all.push({ c, gone: [], after: all.slice(-1) })
    const kinds: string[] = []
    let on: boolean[] = []
    const world = (o: boolean[]) => all.filter((e) => (e.by === undefined || o[e.by]) && !e.gone.some((w) => o[w]))
    // what each has seen: which steps count, and their text by element
    const seen = cs.map(() => [] as boolean[])
    const done = cs.map(() => [] as number[])
    const undone = cs.map(() => [] as number[])
    let letter = 0
    let open: { who: number; w: number; undo: boolean; was: string }[] = []
    let edits = 0
    let since = 0
    for (const [n, ev] of [...k.events, { who: 0, do: 'end', sync: true } as any].entries()) {
      const c = cs[ev.who]
      const mine = seen[ev.who]
      if (ev.do === 'undo' || ev.do === 'redo') {
        const w = (ev.do === 'undo' ? done : undone)[ev.who].pop()
        if (w !== undefined) {
          open.push({ who: ev.who, w, undo: ev.do === 'undo', was: text(c) })
          c.ed[ev.do]()
          ;(ev.do === 'undo' ? undone : done)[ev.who].push(w)
          on[w] = mine[w] = ev.do === 'redo'
          since++
        }
      } else if (ev.do !== 'end') {
        const els = readAs(text(c), world(mine))
        if (!els) return { steps, merge: 'order' }
        const range = ev.do === 'del' || ev.do === 'over'
        let [x, y] = [Math.min(ev.x!, els.length), Math.min(ev.y!, els.length)]
        if (ev.do === 'back') [x, y] = [x - 1, x]
        else if (!range) y = x
        const cut = els.slice(Math.max(0, x), y)
        if (x < 0 || (range && x >= y) || cut.some((e) => e.c === '^') || (ev.do === 'back' && cut[0].c === 'T') || ((ev.do === 'over' || k.doc.includes('^')) && cut.some((e) => e.c === 'T'))) continue
        const w = on.length
        const names = cut.some((e) => e.c === 'T') ? 'over a table' : ev.do === 'type' ? 'typing' : ev.do === 'over' ? 'typing over' : ev.do === 'enter' ? 'split' : ev.do === 'lines' ? 'lines pasted' : cut.some((e) => e.c === '|') ? 'join' : 'deletion'
        const typed = () => String.fromCharCode(0x41 + letter++)
        const put = ev.do === 'enter' ? ['|'] : ev.do === 'type' || ev.do === 'over' ? [typed()] : ev.do === 'lines' ? [typed(), '|', typed()] : []
        const sel = at(place(c.st.blocks, x), place(c.st.blocks, y))
        for (const h of c.ed.history) h.t = 0
        const prev = text(c)
        if (ev.do === 'type' || ev.do === 'over') opInsert(c.ed, sel, put[0])
        else if (ev.do === 'enter') opEnter(c.ed, sel)
        else if (ev.do === 'back') opBackspace(c.ed, at(place(c.st.blocks, x + 1)))
        else if (ev.do === 'lines') opInsertRuns(c.ed, sel, [[{ t: 'text', text: put[0] }], [{ t: 'text', text: put[2] }]])
        else opDelete(c.ed, sel)
        if (text(c) === prev) continue
        kinds.push(names)
        on.push(true)
        mine[w] = true
        for (const e of cut) e.gone.push(w)
        let last = els[x - 1]
        const next = els[y]
        for (const ch of put) {
          const e: El = { c: ch, by: w, gone: [], after: last ? [last] : [] }
          // (what it took the place of may come back on either side)
          all.push((last = e))
        }
        if (put.length && next) next.after.push(last)
        done[ev.who].push(w)
        undone[ev.who] = []
        edits++
        since++
      }
      if (!ev.sync && n < k.events.length) continue
      const mode = since > 1 ? 'at once' : 'in turn'
      since = 0
      await quiet(cs)
      const now = text(cs[0])
      const report = (v: Verdict, why?: string) => { for (const o of open.length ? open : [{ w: -1 }]) steps.push({ kind: o.w < 0 ? 'edit' : kinds[o.w], mode, v, why }) }
      const want = world(on).map((e) => e.c).join('')
      if (cs.some((c) => text(c) !== now)) return report('apart', `${cs.map(text).join(' / ')} for ${want}`), { steps, ...(open.length ? {} : { merge: 'apart' }) }
      if (file && open.length) {
        const again = await load(await cs[ev.who].client.call('save'))
        const saved = text(again)
        again.client.destroy()
        if (saved !== now) return report('file', `${saved} for ${now}`), { steps }
      }
      if (!open.length) {
        if (!reads(now, world(on), all)) return { steps, merge: `${now} for ${want}` }
      } else {
        // the fewest steps left out that make it right
        let best: number | undefined
        for (let m = 0; m < 1 << open.length; m++) {
          const o = [...on]
          open.forEach((s, i) => { if (m & (1 << i)) o[s.w] = s.undo })
          if (reads(now, world(o), all) && (best === undefined || bits(m) < bits(best))) best = m
        }
        if (best === undefined) return report('wrong', `${open[0].was} -> ${now} for ${want}`), { steps }
        open.forEach((s, i) => {
          const left = !!(best! & (1 << i))
          steps.push({ kind: kinds[s.w], mode, v: left ? 'left' : 'right', why: left ? `${s.was} -> ${now} for ${want}` : undefined })
          if (!left) return
          // (it is in neither history then)
          on[s.w] = s.undo
          for (const list of [done, undone]) list[s.who] = list[s.who].filter((w) => w !== s.w)
        })
      }
      open = []
      seen.forEach((_, i) => (seen[i] = [...on]))
    }
    return { steps }
  } catch (e) {
    return { steps: [...steps, { kind: 'edit', mode: '', v: 'error', why: String(e).slice(0, 100) }] }
  } finally {
    // every op as the room has it
    if (process.env.OPS) for (const b of (hub as any).rooms.get('d').log) console.log(b.seq, 'site', b.site, 'base', b.base, ...b.ops.map((o: any) => JSON.stringify({ ...o, ins: o.ins?.map((r: any) => r.text).join(''), next: o.next?.map((p: any) => (p.pid ?? 'T') + ':' + (p.runs ?? []).map((r: any) => r.text).join('')) })))
    cs.forEach((c) => (c.collab.close(), c.client.destroy()))
  }

  /** the elements in the order the text has them */
  function readAs(t: string, els: El[], all = els): El[] | undefined {
    const out: El[] = []
    const up = (e: El, s = new Set<El>()): Set<El> => { for (const x of e.after) if (!s.has(x)) s.add(x), up(x, s); return s }
    const failed = new Set<string>()
    const go = (i: number, left: El[]): boolean => {
      if (!left.length) return i === t.length
      const key = left.map((e) => all.indexOf(e)).join()
      if (failed.has(key)) return false
      for (const e of left) if (e.c === t[i] && ![...up(e)].some((x) => left.includes(x))) { out[i] = e; if (go(i + 1, left.filter((x) => x !== e))) return true }
      failed.add(key)
      return false
    }
    return go(0, els) ? out : undefined
  }
}
const bits = (m: number) => m.toString(2).split('1').length

const HANG = 20000
const guarded = (k: Case, file: boolean) => Promise.race([run(k, file), new Promise<{ steps: Judged[]; merge?: string }>((r) => setTimeout(() => r({ steps: [{ kind: 'edit', mode: '', v: 'error', why: 'hang' }] }), HANG))])
if (count === 'one') {
  console.log(JSON.stringify(await guarded(JSON.parse(arg), true), null, 1))
  process.exit(0)
}
let seed = Number(arg)
const rnd = (n: number) => { seed = (seed + 0x6d2b79f5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n) }
const DOCS = process.env.DOCS?.split(' ') ?? ['abcd', 'abcdef', 'aabb', 'ab|cd', 'abc|de|fg', 'aa|aa|b', 'abTcd', 'abcTde|f', 'aaTab']
const KINDS: Kind[] = ['type', 'type', 'del', 'del', 'over', 'back', 'enter', 'lines']
const table = new Map<string, Record<string, number>>()
const bump = (key: string, v: string) => { const r = table.get(key) ?? {}; r[v] = (r[v] ?? 0) + 1; table.set(key, r) }
let merges = 0
for (let i = 0; i < Number(count); i++) {
  const doc = DOCS[rnd(DOCS.length)]
  const people = 2 + rnd(2)
  const once = rnd(2) === 0
  const events: Event[] = []
  const edit = (who: number): Event => { const x = rnd(doc.length + 2); return { who, do: KINDS[rnd(KINDS.length)], x, y: x + 1 + rnd(4), sync: !once || rnd(2) === 0 } }
  for (let j = 2 + rnd(3); j > 0; j--) events.push(edit(rnd(people)))
  events[events.length - 1].sync = true
  for (let j = 3 + rnd(4); j > 0; j--) events.push(rnd(5) ? { who: rnd(people), do: rnd(3) ? 'undo' : 'redo', sync: !once || rnd(2) === 0 } : edit(rnd(people)))
  const k: Case = { doc, people, events }
  if (process.env.EACH) console.error(i, JSON.stringify(k))
  const r = await guarded(k, i % 4 === 0)
  if (r.merge) merges++
  for (const s of r.steps) {
    if (s.kind === 'edit') continue
    bump(`${s.kind} | ${s.mode}`, s.v)
    if (process.env.LOG && s.v !== 'right') console.log(s.v, s.kind, s.mode, s.why, JSON.stringify(k))
  }
  for (const s of r.steps) if (s.v === 'error' && s.kind === 'edit') bump('errors', s.why ?? '')
}
console.log(JSON.stringify({ root, count, seed: arg, merges, table: Object.fromEntries([...table].sort()) }))
process.exit(0)
