/**
 * Two people at the same moment in one link that the file writes as a HYPERLINK field: the one takes it off or gives it
 * another address, the other does so too, or edits its words. The words stand once, and what each did with them is kept.
 */
import { describe, expect, test } from 'bun:test'
import { cutsOf, reviewSteps } from '../src/collab/docx-review'
import type { Block, Paragraph } from '../src/core/docx/types'
import type { DocxCommit } from '../src/react/docx/DocxEditor'
import { opDelete, opInsert } from '../src/react/edit/input'
import { runsText, type RRun } from '../src/react/edit/rich'
import { Rng } from './collab-fuzz-lib'
import { field, p, run } from './docx-holds'
import { docxRoom } from './docx-room'
import { problems } from './docx-valid'

/** each paragraph as it reads: `‹…›` what a field links, `<…>` what an element does, `*…*` bold, `[…]` what is no text */
const reads = (blocks: Block[]) =>
  blocks.map((b) => {
    if (b.t !== 'p') return ''
    const open: boolean[] = []
    const out = b.runs.map((r) => {
      const linked = !open.includes(true) && !!(r as { lk?: string }).lk
      let x = r.t === 'text' ? (r.s?.b ? `*${r.text}*` : r.text) : `[${r.t}]`
      if (r.t === 'shape' && !r.w) {
        if (r.fc === 'b') open.push(false)
        if (r.fc === 's' && r.link) open[open.length - 1] = true
        x = r.fc === 's' && r.link ? '‹' : r.fc === 'e' && open.pop() ? '›' : ''
      }
      return linked ? `<${x}>` : x
    })
    return out.join('').replaceAll('><', '').replaceAll('**', '')
  })

const link = (inside: string, n = 1) => field(`HYPERLINK "https://old.example/${n}"`, inside)
const symbol = '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>'
const SEE = p(run('See '), link(run('house')), run(' now'))
/** where the words of the link begin: after 4 characters, and the start, the instruction and the middle mark of the field */
const H = 7

async function open(body = SEE) {
  const room = await docxRoom(body, reads)
  const both = [room.a, room.b]
  for (const c of both) c.ed.input.sel = () => c.ed.input.lastSel
  type Copy = typeof room.a
  const at = (c: Copy, o: number, f = o, pa = '0', pf = pa) => (c.ed.input.lastSel = { a: { pa, o }, f: { pa: pf, o: f } })
  const text = (c: Copy, pa = '0') => runsText((c.blocks[+pa] as Paragraph).runs as RRun[])
  const all = (c: Copy, pa: string) => at(c, 0, text(c, pa).length, '0', pa)
  const does = {
    off: (c: Copy) => c.ed.setLink(null, at(c, H + 1)),
    new: (c: Copy) => c.ed.setLink('https://new.example/b', at(c, H + 1)),
    other: (c: Copy) => c.ed.setLink('https://other.example/c', at(c, H + 1)),
    types: (c: Copy) => opInsert(c.ed, at(c, H + 2), 'Z'),
    'types over': (c: Copy) => opInsert(c.ed, at(c, H + 1, H + 3), 'Z'),
    deletes: (c: Copy) => opDelete(c.ed, at(c, H + 1, H + 3)),
    bold: (c: Copy) => (at(c, H + 1, H + 3), c.ed.toggle('b')),
    'all off': (c: Copy) => c.ed.setLink(null, all(c, '0')),
    'off in both': (c: Copy) => c.ed.setLink(null, all(c, '1')),
    'new in both': (c: Copy) => c.ed.setLink('https://new.example/b', all(c, '1')),
    'types in the second': (c: Copy) => opInsert(c.ed, at(c, H + 2, H + 2, '1'), 'Z'),
  }
  /** what the two hold, each a file Word opens */
  const shows = async () => {
    const now = (await room.shows()) as string[]
    const [x, y] = [await room.a.xml(), await room.b.xml()]
    expect(y).toBe(x)
    expect(problems(x)).toEqual([])
    return now.join('|')
  }
  /** each does their part before they hear of the other's; the room has that of `first` first */
  const atOnce = async (first: number, ...parts: ((c: Copy) => unknown)[]) => {
    for (const c of both) c.line.drop()
    for (const [i, part] of parts.entries()) await part(both[i])
    both[first].line.connect()
    for (let i = 0; i < 2000 && (both[first].collab.pending || both[first].collab.status !== 'live'); i++) await new Promise<void>((r) => setImmediate(r))
    both[1 - first].line.connect()
    return shows()
  }
  return { ...room, at, text, does, shows, atOnce }
}

describe('two people at the same moment in one link that is a field', () => {
  /** what there is after both: with Ann's first in the room, with Bob's first */
  for (const [ann, bob, ...want] of [
    ['off', 'off', 'See house now', 'See house now'],
    ['new', 'new', 'See <house> now', 'See <house> now'],
    ['new', 'other', 'See <house> now', 'See <house> now'],
    ['off', 'new', 'See <house> now', 'See house now'],
    ['off', 'types', 'See hoZuse now', 'See hoZuse now'],
    ['off', 'types over', 'See hZse now', 'See hZse now'],
    ['off', 'deletes', 'See hse now', 'See hse now'],
    ['off', 'bold', 'See h*ou*se now', 'See h*ou*se now'],
    ['new', 'types', 'See <ho>Z<use> now', 'See <ho>Z<use> now'],
    ['new', 'deletes', 'See <hse> now', 'See <hse> now'],
    ['new', 'bold', 'See <h*ou*se> now', 'See <h*ou*se> now'],
  ] as const)
    test(`${ann}, ${bob}`, async () => {
      for (const first of [0, 1]) {
        const { a, b, does, shows, atOnce } = await open()
        const was = await shows()
        expect(was).toBe('See ‹house› now')
        expect(await atOnce(first, does[ann], does[bob])).toBe(want[first])
        // (an undo leaves out what somebody else typed or deleted in since)
        if (!['types', 'types over', 'deletes'].includes(bob)) {
          for (const c of [b, a]) {
            c.ed.undo()
            await shows()
          }
          expect(await shows()).toBe(was)
        }
      }
    })

  test('the address is the one given last', async () => {
    for (const first of [0, 1]) {
      const { a, does, atOnce } = await open()
      await atOnce(first, does.new, does.other)
      const id = /<w:hyperlink r:id="(\w+)"[^>]*><w:r>.*?house/.exec(await a.xml())![1]
      const given = (a.blocks[0] as Paragraph).runs.flatMap((r) => (r.t === 'text' && r.href ? [[r.lk, r.href]] : []))
      expect(given).toEqual([[`r:${id}`, first ? 'https://new.example/b' : 'https://other.example/c']])
    }
  })

  test('with a symbol and a page number in it: they go with the words', async () => {
    const [words, number] = [run('house') + symbol, field('PAGEREF _Toc1', run('7'))]
    for (const [inside, reads] of [[words + number, 'house[ref]7'], [number + words, '7house[ref]']] as const)
      for (const first of [0, 1]) {
        const { a, does, shows, atOnce } = await open(p(run('See '), link(inside), run(' and '), link(run('mouse'), 2)))
        expect(await shows()).toBe(`See ‹${reads}› and ‹mouse›`)
        const o = inside.startsWith(words) ? H + 1 : H + 5
        const [off, next] = [null, 'https://new.example/b'].map((url) => (c: typeof a) => c.ed.setLink(url, (c.ed.input.lastSel = { a: { pa: '0', o }, f: { pa: '0', o } })))
        expect(await atOnce(first, off, next)).toBe(`See ${first ? reads : `<${reads}>`} and ‹mouse›`)
        expect(await atOnce(first, does['all off'], does['all off'])).toBe(`See ${reads} and mouse`)
      }
  })

  test('two links side by side, and one in another', async () => {
    for (const [body, reads] of [[link(run('one')) + link(run('two'), 2), '‹one›‹two›'], [link(run('o') + link(run('net'), 2) + run('wo')), '‹o‹net›wo›']])
      for (const first of [0, 1]) {
        const { does, shows, atOnce } = await open(p(run('See '), body))
        expect(await shows()).toBe(`See ${reads}`)
        expect(await atOnce(first, does['all off'], does['all off'])).toBe('See onetwo')
      }
  })

  test('a link that ends, or begins, where the link around it does: its own marks go', async () => {
    const [net, house] = [run('net'), run('house')]
    // (also where both have one address)
    for (const n of [1, 2])
      for (const [inside, reads, o, from, to, left] of [
        [net + link(house, n), '‹net‹house››', H + 7, H + 2, H + 13, '‹ne›'],
        [link(house, n) + net, '‹‹house›net›', H + 4, H - 3, H + 10, '‹et›'],
      ] as const)
        for (const first of [0, 1]) {
          const { at, shows, atOnce } = await open(p(run('See '), link(inside), run(' now')))
          expect(await shows()).toBe(`See ${reads} now`)
          // (the other deletes its words, and a letter beside them, up to the edge of the link around it)
          expect(await atOnce(first, (c) => c.ed.setLink(null, at(c, o)), (c) => opDelete(c.ed, at(c, from, to)))).toBe(`See ${left} now`)
        }
  })

  test('all links of a paragraph, while a table is pasted in the first: none keeps one of its marks', async () => {
    const table = { files: [], getData: (type: string) => (type === 'text/html' ? '<table><tr><td>t</td></tr></table>' : '') } as unknown as DataTransfer
    for (const first of [0, 1]) {
      const { at, does, atOnce } = await open(p(run('See '), link(run('one')), run(' and '), link(run('two'), 2)))
      expect(await atOnce(first, does['all off'], (c) => c.ed.pasteRich(at(c, H + 1, H + 2), table))).toBe('See oe|| and two')
    }
  })
})

describe('the same over several paragraphs', () => {
  const TWO = SEE + p(run('Was '), link(run('mouse'), 2), run(' old'))
  for (const [ann, bob, want] of [
    ['off in both', 'off in both', 'See house now|Was mouse old'],
    ['new in both', 'new in both', '<See house now>|<Was mouse old>'],
    ['off in both', 'off', 'See house now|Was mouse old'],
    ['off in both', 'types', 'See hoZuse now|Was mouse old'],
    ['off in both', 'types in the second', 'See house now|Was moZuse old'],
    ['off in both', 'deletes', 'See hse now|Was mouse old'],
    ['off in both', 'bold', 'See h*ou*se now|Was mouse old'],
  ] as const)
    test(`${ann}, ${bob}`, async () => {
      for (const first of [0, 1]) {
        const { does, shows, atOnce } = await open(TWO)
        expect(await shows()).toBe('See ‹house› now|Was ‹mouse› old')
        expect(await atOnce(first, does[ann], does[bob])).toBe(want)
      }
    })
})

test('links given and taken off, letters typed and made bold by two, much of it at the same moment: each letter is there once', async () => {
  const body = p(run('ab'), link(run('cde') + symbol), run('fg'), link(field('PAGEREF _Toc1', run('1')) + run('hij'), 2), link(run('klm'), 3)) + p(link(run('nop'), 4), run('qr'))
  for (let seed = 1; seed <= 12; seed++) {
    const rng = new Rng(seed)
    const { a, b, text, at, shows, atOnce } = await open(body)
    const [did, typed]: string[][] = [[], []]
    const step = () => {
      const [what, pa, from, n] = [rng.pick(['new', 'off', 'off', 'types', 'bold']), rng.pick(['0', '1']), rng.next(), rng.range(1, 6)]
      const letter = 'ABCDEFGHIJKLMNO'[typed.length]
      if (what === 'types') typed.push(letter)
      return async (c: typeof a) => {
        const o = Math.floor(from * text(c, pa).length)
        const sel = at(c, o, what === 'types' ? o : Math.min(text(c, pa).length, o + n), pa)
        did.push(`${c === a ? 'Ann' : 'Bob'} ${what} ${pa}:${o}-${sel.f.o}`)
        if (what === 'types') opInsert(c.ed, sel, letter)
        else if (what === 'bold') c.ed.toggle('b')
        else await c.ed.setLink(what === 'new' ? `https://new.example/${n}` : null, sel)
      }
    }
    for (let i = 0; i < 5; i++) {
      await atOnce(rng.int(2), step(), step())
      if (rng.chance(0.5)) await step()(rng.pick([a, b]))
      const now = await shows().catch((e) => Promise.reject(new Error(`seed ${seed}: ${did.join(', ')}: ${e.message}`)))
      const letters = [...now.replace(/\[.*?\]|[^a-zA-Z0-9]/g, '')].sort().join('')
      expect([seed, did, letters]).toEqual([seed, did, ['1', ...typed, ...'abcdefghijklmnopqr'].join('')])
    }
  }
})

test('what such a change says it did: the look of the words, and the marks taken out', async () => {
  const { a } = await open(SEE + p(link(run('mouse'), 2)))
  let got: Extract<DocxCommit, { kind: 'paras' }> | undefined
  const made = async (o: number, end: number, pf: string) => {
    a.ed.onCommit = (c) => void (c.kind === 'paras' && (got = c))
    await a.ed.setLink(null, { a: { pa: '0', o }, f: { pa: pf, o: end } })
    return [got!.before, got!.next] as [Paragraph[], Paragraph[]]
  }
  const [x, y] = await made(H + 1, H + 1, '0')
  const steps = reviewSteps(x[0], y[0])!.map(({ splice: { at, del, ins, look, kept } }) => [at, del, runsText(ins as RRun[]), look, kept])
  expect(steps).toEqual([[H, 5, 'house', true, undefined], [4, 9, 'house', undefined, [[3, 0, 5]]]])
  // (the undo is one range)
  expect(reviewSteps(y[0], x[0])).toBeUndefined()
  await a.ed.undo()
  const [both, none] = await made(0, H - 2, '1')
  expect(cutsOf(both, none, got!)).toEqual([[4, 3, 0], [12, 1, 0], [18, 3, 0], [26, 1, 0]])
  expect(cutsOf(none, both, got!)).toBeUndefined()
  // (paragraphs that go as a whole)
  expect(cutsOf(both, [], got!)).toBeUndefined()
})
