/**
 * Two or three people change the text of one paragraph at the same moment (`across`, #149, #172): what one typed is there
 * once, what one took out is gone, a look goes to what is left of its text, and no emoji, which is two UTF-16 units, is cut
 * in half.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { diffRuns, spliceRuns } from '../src/collab/docx'
import { across, keeps, type Splice } from '../src/collab/docx-text'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { Inline } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, sliceRuns, textDiff, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'

/** half an emoji, or what a file has in its place */
const HALF = /[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]|\ufffd/

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type Copy = Awaited<ReturnType<typeof load>>
const shows = (x: Copy) => x.st.blocks.map((b) => (b.t === 'p' ? runsText(b.runs as RRun[]) : ''))

type Edit = (x: Copy) => void
const at = (a: number, z = a): Sel => ({ a: { pa: '0', o: a }, f: { pa: '0', o: z } })
const put = (a: number, z: number, text: string): Edit => (x) => opInsert(x.ed, at(a, z), text)
const cut = (a: number, z: number): Edit => (x) => opDelete(x.ed, at(a, z))
const enter = (a: number, z: number): Edit => (x) => opEnter(x.ed, at(a, z))
const undo: Edit = (x) => x.ed.undo()
const redo: Edit = (x) => x.ed.redo()
const boldIn = (a: number, z: number): Edit => (x) => {
  x.ed.input.lastSel = at(a, z)
  x.ed.toggle('b')
}
const bold = boldIn(0, 4)

/** the paragraphs `texts`, open for A and B */
const room = (...texts: string[]) => roomOf(['A', 'B'], texts)
const roomOf = (users: string[], texts: string[]) => roomOn(users, texts.map((t) => para(t)).join(''))
async function roomOn(users: string[], body: string) {
  const src = await bareDocx(body)
  const hub = new CollabHub()
  const all = await Promise.all(
    users.map(async (user) => {
      const x = await load(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name: user } }) }
    }),
  )
  const quiet = async () => {
    for (let i = 0; i < 2000; i++) {
      await new Promise((r) => (i < 60 ? setImmediate(r) : setTimeout(r, 1)))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.session.rev === all[0].collab.session.rev) && all.every((x) => !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live')) return
    }
    throw new Error('did not settle')
  }
  await quiet()
  return { all, quiet, close: () => all.forEach((x) => (x.collab.close(), x.client.destroy())) }
}

describe('two people and an emoji', () => {
  // (the edits of a step are made at the same time)
  const cases: [name: string, steps: [a?: Edit, b?: Edit][], want: string[], firstB?: string[]][] = [
    ['replaced, the text made bold, undone', [[put(1, 3, '😂')], [undefined, bold], [undo]], ['a😀b']],
    ['replaced by one with the same second half, made bold, undone', [[put(1, 3, '🈀')], [undefined, bold], [undo]], ['a😀b']],
    ['replaced and deleted', [[put(1, 3, '😂'), cut(1, 3)]], ['a😂b']],
    ['replaced and deleted with what is before it', [[put(1, 3, '😂'), cut(0, 3)]], ['😂b']],
    ['another put before it and it deleted', [[put(1, 1, '😂'), cut(1, 3)]], ['a😂b']],
    ['replaced by both', [[put(1, 3, '😂'), put(1, 3, '🈀')]], ['a🈀😂b'], ['a😂🈀b']],
    ['a letter put before it, two put there and one deleted', [[put(0, 0, 'x'), (x) => (put(0, 0, '😀😂')(x), cut(0, 2)(x))]], ['x😂a😀b'], ['😂xa😀b']],
    ['a letter put before it, two letters put there and one deleted', [[put(0, 0, 'x'), (x) => (put(0, 0, 'pq')(x), cut(0, 1)(x))]], ['xqa😀b'], ['qxa😀b']],
    ['b typed over, and all of it by as many units', [[put(3, 4, 'x'), put(1, 4, 'c😀')]], ['ac😀x']],
    ['replaced, and typed over with more typed in that', [[put(1, 3, '😂'), (x) => (put(0, 3, 'xyz')(x), put(2, 2, 'w')(x))]], ['xywz😂b']],
    ['b typed over, and it with an emoji more that is deleted again', [[put(3, 4, '😄'), (x) => (put(3, 4, 'y🈀')(x), cut(4, 6)(x))]], ['a😀y😄'], ['a😀😄y']],
    ['replaced, the text made bold', [[put(1, 3, '😂'), bold]], ['a😂b']],
    ['replaced, the text made bold at the same moment, undone', [[put(1, 3, '😂'), bold], [undo]], ['a😀b']],
    ['replaced and made bold, undone', [[put(1, 3, '😂'), boldIn(1, 3)], [undo]], ['a😀b']],
    ['replaced and made bold, undone and done again', [[put(1, 3, '😂'), boldIn(1, 3)], [undo], [redo]], ['a😂b']],
    ['replaced and a paragraph started over it', [[put(1, 3, '😂'), enter(1, 3)]], ['a', '😂b']],
  ]
  for (const [name, steps, want, firstB = want] of cases)
    for (const first of ['A', 'B'])
      test(`${name} (${first} first)`, async () => {
        const { all, quiet, close } = await room('a😀b')
        for (const [a, b] of steps) {
          for (const who of first === 'A' ? [0, 1] : [1, 0]) [a, b][who]?.(all[who])
          await quiet()
        }
        for (const x of all) {
          expect(shows(x)).toEqual(first === 'A' ? want : firstB)
          const again = await load(await x.client.call('save'))
          expect(shows(again)).toEqual(first === 'A' ? want : firstB)
          again.client.destroy()
        }
        close()
      })
})

describe('one deletes a part of what the other types over', () => {
  // (b and c of abcd become Q)
  for (const [name, a, z, want] of [['the start', 1, 2, 'aQd'], ['the end', 2, 3, 'aQd'], ['the start and more', 0, 2, 'Qd'], ['the end and more', 2, 4, 'aQ']] as const)
    for (const first of [0, 1])
      test(`${name} (${'AB'[first]} first)`, async () => {
        const { all, quiet, close } = await room('abcd')
        for (const who of [first, 1 - first]) [put(1, 3, 'Q'), cut(a, z)][who](all[who])
        await quiet()
        expect(all.map(shows)).toEqual([[want], [want]])
        close()
      })
})

test('two changes of one text give the same, whichever is made first', () => {
  const run = (text: string, s = {}): Inline[] => (text ? [{ t: 'text', text, s } as Inline] : [])
  const doc = run('abcde')
  const all = (letters: string, look: object) => {
    const out: Splice[] = []
    for (let at = 0; at <= 5; at++)
      for (let del = 0; at + del <= 5; del++) {
        for (let n = del ? 0 : 1; n <= 3; n++) out.push({ at, del, ins: run(letters.slice(0, n)) })
        if (del) out.push({ at, del, ins: run('abcde'.slice(at, at + del), look), look: true })
      }
    return out
  }
  const make = (d: Inline[], x: Splice) => spliceRuns(d, x.at, x.del, x.ins)
  for (const op of all('XYZ', { i: true }))
    for (const prior of all('PQR', { b: true })) {
      const [then, before] = across(op, prior)
      const got = make(make(doc, prior), then)
      expect(got).toEqual(make(make(doc, op), before))
      // all that was typed is there, and of the rest what neither took out
      const left = [...'abcde'].filter((_, i) => [op, prior].every((x) => x.look || i < x.at || i >= x.at + x.del))
      const text = runsText(got as RRun[])
      expect(text.replace(/[P-Z]/g, '')).toBe(left.join(''))
      for (const x of [op, prior]) if (!x.look) expect(text).toContain(runsText(x.ins as RRun[]))
      // (a look is on what is left of its text, where the other gave none)
      if (prior.look && !op.look) for (const [i, c] of [...'abcde'].entries()) if (left.includes(c)) expect((sliceRuns(got as RRun[], text.indexOf(c), text.indexOf(c) + 1)[0].s as { b?: boolean }).b ?? false).toBe(i >= prior.at && i < prior.at + prior.del)
    }
})

describe('changes made one after the other, and by three', () => {
  const run = (text: string): Inline[] => (text ? [{ t: 'text', text, s: {} } as Inline] : [])
  /** every change of a text of `n` letters: `l` put in, letters taken out, or both */
  const edits = (n: number, l: string) => {
    const out: Splice[] = []
    for (let at = 0; at <= n; at++) for (let del = 0; at + del <= n; del++) for (const ins of del ? ['', l] : [l]) out.push({ at, del, ins: run(ins) })
    return out
  }
  const make = (doc: string, x: Splice) => {
    const put = runsText(x.ins as RRun[])
    // (what it says it keeps is there, and in what it puts)
    if (!keeps(x) || x.kept?.some(([from, to, n]) => doc.slice(x.at + from, x.at + from + n) !== put.slice(to, to + n))) throw new Error(`${doc} ${JSON.stringify(x)}`)
    return doc.slice(0, x.at) + put + doc.slice(x.at + x.del)
  }
  const sorted = (s: string) => [...s].sort().join('')

  /** `later`, made without `first`, after it: the text, and that of who made `later` */
  const both = (first: Splice[], later: Splice[]) => {
    let doc = first.reduce(make, 'abc')
    let theirs = first
    for (let op of later) {
      theirs = theirs.map((p) => {
        const [o, q] = across(op, p)
        op = o
        return q
      })
      doc = make(doc, op)
    }
    return [doc, theirs.reduce(make, later.reduce(make, 'abc'))]
  }

  test('what one typed and took out again stays out, whatever the other did', () => {
    const [bad, own] = [[] as string[], (s: string) => s.replace(/[abc]/g, '')]
    for (const a1 of edits(3, 'X')) {
      const one = make('abc', a1)
      for (const a2 of edits(one.length, 'W')) {
        const a = make(one, a2)
        for (const b1 of edits(3, 'Y')) {
          const b = make('abc', b1)
          const want = sorted([...'abc'].filter((c) => a.includes(c) && b.includes(c)).join('') + own(a) + own(b))
          for (const [first, later] of [[[a1, a2], [b1]], [[b1], [a1, a2]]]) {
            const [doc, theirs] = both(first, later)
            if (doc !== theirs || sorted(doc) !== want) bad.push(`${JSON.stringify([first, later])} ${doc} ${theirs}`)
          }
        }
      }
    }
    expect(bad).toEqual([])
  })

  test('what one typed is there once when two others took out what is around it', () => {
    const bad: string[] = []
    for (const x of edits(3, 'X'))
      for (const y of edits(3, 'Y'))
        for (const z of edits(3, 'Z')) {
          const y2 = across(y, x)[0]
          const [doc, theirs] = both([x, y2], [z])
          const left = [...'abc'].filter((_, i) => [x, y, z].every((e) => i < e.at || i >= e.at + e.del)).join('')
          if (doc !== theirs || sorted(doc) !== sorted(left + [x, y, z].map((e) => runsText(e.ins as RRun[])).join(''))) bad.push(`${JSON.stringify([x, y, z])} ${doc} ${theirs}`)
        }
    expect(bad).toEqual([])
  })

  test('a peer may say anything of what it keeps', () => {
    const x = (kept: unknown): Splice => ({ at: 0, del: 4, ins: run('XY'), kept: kept as Splice['kept'] })
    expect(keeps(x([[1, 0, 1], [3, 1, 1]]))).toBe(true)
    for (const kept of [null, 1, 'a', {}, [], [1], [[1, 0]], [['1', 0, 1]], [[-1, 0, 1]], [[0, 0, 0]], [[1, 0, 3]], [[4, 0, 1]], [[2, 1, 1], [1, 0, 1]], [[NaN, 0, 1]], [[0, 0, 2 ** 60]]]) expect(keeps(x(kept))).toBe(false)
    const many = Array.from({ length: 1001 }, (_, i) => [2 * i, 2 * i, 1])
    expect(keeps({ at: 0, del: 3000, ins: run('x'.repeat(3000)), kept: many as Splice['kept'] })).toBe(false)
  })

  test('a word typed and corrected while the other deletes the text around it', async () => {
    for (const first of [0, 1]) {
      const { all, quiet, close } = await room('abc')
      const does: Edit[] = [(x) => (put(1, 1, 't')(x), put(2, 2, 'e')(x), put(3, 3, 'h')(x), cut(2, 4)(x), put(2, 2, 'h')(x), put(3, 3, 'e')(x)), cut(0, 3)]
      for (const who of [first, 1 - first]) does[who](all[who])
      await quiet()
      expect(all.map(shows)).toEqual([['the'], ['the']])
      close()
    }
  })

  // (which of equal letters an edit is of is told by where it was made, not by the text)
  const alike: [name: string, a: Edit, b: Edit[], want: string][] = [
    ['typed over, and then the letters after it', cut(1, 3), [put(0, 1, 'ab'), put(2, 4, 'YZ')], 'abYZ'],
    ['typed over by two', cut(1, 3), [put(0, 1, 'aa'), put(1, 2, 'bb')], 'abb'],
  ]
  for (const [name, a, b, want] of alike)
    test(`equal letters: ${name}`, async () => {
      for (const first of [0, 1]) {
        const { all, quiet, close } = await room('abc')
        for (const who of [first, 1 - first]) for (const edit of who ? b : [a]) edit(all[who])
        await quiet()
        expect(all.map(shows)).toEqual([[want], [want]])
        close()
      }
    })

  test('text typed over by the same keeps the look another gives it', async () => {
    for (const first of [0, 1]) {
      const { all, quiet, close } = await room('abcd')
      for (const who of [first, 1 - first]) [put(1, 3, 'bc'), boldIn(1, 3)][who](all[who])
      await quiet()
      for (const x of all) expect((x.st.blocks[0] as { runs: RRun[] }).runs.map((r) => [runsText([r]), !!(r.s as { b?: boolean }).b])).toEqual([['a', false], ['bc', true], ['d', false]])
      close()
    }
  })

  test('very many texts typed in one that two others delete', () => {
    const n = 1000
    const x: Splice[] = Array.from({ length: n }, (_, i) => ({ at: 2 * i + 1, del: 0, ins: run('X') }))
    const t = performance.now()
    let doc = x.reduce(make, 'a'.repeat(n + 1))
    for (let k = 0; k < 2; k++) {
      let op: Splice = { at: 0, del: n + 1, ins: [] }
      for (const p of x) op = across(op, p)[0]
      if (k) op = across(op, { at: 0, del: 2 * n + 1, ins: run('X'.repeat(n)), kept: x.map((_, i) => [2 * i + 1, i, 1]) })[0]
      doc = make(doc, op)
    }
    expect(doc).toBe('X'.repeat(n))
    expect(performance.now() - t).toBeLessThan(10_000)
  })

  test('an emoji put in while two others delete, or type over, what is around it', async () => {
    for (const [last, text] of [[cut(0, 2), ''], [put(0, 2, 'Z'), 'Z']] as const)
      for (const order of [[0, 1, 2], [2, 1, 0], [1, 0, 2]]) {
        // (all deleted first: both are typed at the one place left, the later one's goes after)
        const want = order[0] === 1 ? `😀${text}` : `${text}😀`
        const { all, quiet, close } = await roomOf(['A', 'B', 'C'], ['abc'])
        for (const who of order) [put(1, 1, '😀'), cut(0, 3), last][who](all[who])
        await quiet()
        expect(all.map(shows)).toEqual([[want], [want], [want]])
        const again = await load(await all[0].client.call('save'))
        expect(shows(again)).toEqual([want])
        again.client.destroy()
        close()
      }
  })
})

describe('undo and redo of typing where others changed the text at the same moment', () => {
  type Then = [who: number, what: 'undo' | 'redo', want: string]
  const cases: [name: string, doc: string, edits: [from: number, to: number, text: string][][], order: number[], start: string, then: Then[]][] = [
    ['an emoji typed over, then that and a letter in one step, another typing after it', 'a😀c', [[[1, 3, 'X'], [1, 3, 'Y']], [[3, 3, 'Z']]], [0, 1], 'aYZ', [[0, 'undo', 'a😀Zc'], [0, 'redo', 'aYZ']]],
    ['typed over with an emoji in it, two typing before and after that', 'a😀c', [[[0, 3, 'X']], [[1, 1, 'Y']], [[3, 3, 'Z']]], [0, 1, 2], 'XYZc', [[0, 'undo', 'aY😀Zc'], [0, 'redo', 'XYZc'], [0, 'undo', 'aY😀Zc']]],
    ['typed before and over text in one step, two typing in that at one place', 'abcd', [[[2, 2, 'X'], [2, 5, 'Y']], [[2, 2, 'Q']], [[2, 2, 'R']]], [0, 1, 2], 'abYQR', [[0, 'undo', 'abQRcd'], [0, 'redo', 'abYQR']]],
    ['typed before and over text in one step, two typing in that', 'abcd', [[[2, 2, 'X'], [2, 5, 'Y']], [[2, 2, 'Q']], [[3, 3, 'R']]], [0, 1, 2], 'abYQR', [[0, 'undo', 'abQcRd'], [0, 'redo', 'abYQR']]],
    ['typed before and over text in one step, two typing in that and after it', 'abcd', [[[2, 2, 'X'], [2, 5, 'Y']], [[2, 2, 'Q']], [[4, 4, 'R']]], [0, 1, 2], 'abYQR', [[0, 'undo', 'abQcdR'], [0, 'redo', 'abYQR']]],
    ['typed where the other deletes all, which comes back in between', 'abc', [[[1, 1, 'X']], [[0, 3, '']]], [0, 1], 'X', [[0, 'undo', ''], [1, 'undo', 'abc'], [0, 'redo', 'aXbc']]],
  ]
  for (const [name, doc, edits, order, start, then] of cases)
    for (const cell of [false, true])
      test(`${name}${cell ? ', in a cell' : ''}`, async () => {
        const src = cell ? table([[doc]]) + para('e') : para(doc)
        const { all, quiet, close } = await roomOn(['A', 'B', 'C'].slice(0, edits.length), src)
        const pa = cell ? '0.0.0.0' : '0'
        const text = (x: Copy) => {
          const b = x.st.blocks[0]
          const p = b.t === 'tbl' ? b.rows[0].cells[0].blocks[0] : b
          return p.t === 'p' ? runsText(p.runs as RRun[]) : ''
        }
        const check = async (want: string) => {
          await quiet()
          for (const x of all) {
            expect(text(x)).toBe(want)
            const again = await load(await x.client.call('save'))
            expect(text(again)).toBe(want)
            again.client.destroy()
          }
        }
        for (const who of order)
          for (const [from, to, t] of edits[who]) {
            const sel = { a: { pa, o: from }, f: { pa, o: to } }
            if (t) opInsert(all[who].ed, sel, t, { label: 'type' })
            else opDelete(all[who].ed, sel)
          }
        await check(start)
        for (const [who, what, want] of then) {
          all[who].ed[what]()
          await check(want)
        }
        close()
      })
})

describe('text typed over at the same moment as a paragraph is split there', () => {
  type Do = [edit: 'type' | 'enter', from: [number, number], to?: [number, number], text?: string]
  const cases: [name: string, first: Do[], second: Do[], want: string[]][] = [
    ['an emoji put in, then text before it', [['type', [0, 0], [0, 3], 'x']], [['type', [0, 2], [0, 3], '😃'], ['enter', [0, 1]], ['type', [1, 1], [1, 1], 'P']], ['x', 'P😃']],
    ['the split sequenced first', [['type', [0, 2], [0, 3], '😀'], ['enter', [0, 1]]], [['type', [0, 0], [0, 3], '😃'], ['type', [0, 2], [0, 2], 'P']], ['😃', '😀P']],
    ['an emoji at the end by both, one typed over again', [['type', [0, 3], [0, 3], '😀'], ['enter', [0, 1]]], [['type', [0, 3], [0, 3], '😃'], ['type', [0, 0], [0, 3], 'P'], ['type', [0, 1], [0, 3], 'W']], ['P', '😀W']],
  ]
  for (const [name, first, second, want] of cases)
    test(name, async () => {
      const { all, quiet, close } = await room('abc')
      ;[first, second].forEach((l, who) => {
        for (const [edit, [p, o], [q, z] = [p, o], text] of l) {
          const sel = { a: { pa: String(p), o }, f: { pa: String(q), o: z } }
          if (edit === 'enter') opEnter(all[who].ed, sel)
          else opInsert(all[who].ed, sel, text!)
        }
      })
      await quiet()
      expect(all.map(shows)).toEqual([want, want])
      close()
    })
})

test('whatever two people type, replace, delete, split and join at the same moment, nothing is lost that neither deleted', async () => {
  let seed = 7
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  for (let i = 0; i < 300; i++) {
    const { all, quiet, close } = await room('a😁c', 'de')
    const left = [...'😀😂😃😄😅😆🈀🈂🈚🤀🤂🤃pqrstuvwxyz']
    const kept = new Set('a😁cde')
    const said: string[] = []
    for (const x of rnd(2) ? all : [...all].reverse()) {
      const text = [...'a😁c\nde']
      const place = (n: number) => {
        const lines = text.slice(0, n).join('').split('\n')
        return { pa: String(lines.length - 1), o: lines[lines.length - 1].length }
      }
      for (let k = rnd(3); k >= 0; k--) {
        const [from, what] = [rnd(text.length + 1), rnd(4)]
        const to = !what || what === 1 || from === text.length ? from : Math.min(from + 1 + rnd(3), text.length)
        const sel = { a: place(from), f: place(to) }
        const typed = !what ? ['\n'] : what === 3 && to > from ? [] : left.splice(rnd(left.length - 1), 1 + rnd(2))
        if (!what) opEnter(x.ed, sel)
        else if (typed.length) opInsert(x.ed, sel, typed.join(''))
        else opDelete(x.ed, sel)
        said.push(`${all.indexOf(x) ? 'B' : 'A'}${from}-${to}+${typed.join('')}`)
        typed.forEach((c) => c !== '\n' && kept.add(c))
        text.splice(from, to - from, ...typed).forEach((c) => kept.delete(c))
      }
    }
    await quiet()
    const [a, b] = all.map((x) => shows(x).join('\n'))
    expect([b, HALF.test(a), said, [...kept].filter((c) => !a.includes(c))]).toEqual([a, false, said, []])
    close()
  }
}, 60_000)

test('what changed between two texts is whole characters', () => {
  let seed = 172
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const text = () => Array.from({ length: rnd(6) }, () => ['a', 'b', '😀', '😂', '🈀', '🈂'][rnd(6)]).join('')
  const run = (s: string): Inline[] => (s ? [{ t: 'text', text: s, s: {} } as Inline] : [])
  for (let i = 0; i < 20_000; i++) {
    const [a, b] = [text(), text()]
    const d = textDiff(a, b)
    const r = diffRuns(run(a), run(b))
    if (!d) {
      expect([a, r]).toEqual([b, null])
      continue
    }
    const ins = b.slice(d.at, d.at + d.ins)
    expect(a.slice(0, d.at) + ins + a.slice(d.at + d.del)).toBe(b)
    expect(runsText(spliceRuns(run(a), r!.at, r!.del, r!.ins) as RRun[])).toBe(b)
    for (const part of [ins, a.slice(0, d.at), a.slice(d.at, d.at + d.del), runsText(r!.ins as RRun[]), a.slice(0, r!.at), a.slice(r!.at, r!.at + r!.del)]) expect(part).not.toMatch(HALF)
  }
})
