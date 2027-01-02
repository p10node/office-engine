/**
 * Accept all and Reject all in a room: two paragraphs that become one look as the second one (#1533), in every copy, in
 * the saved file and in the text download, whatever another person does at the same moment.
 * More of the made-up documents: SEEDS=500 bun test test/collab-docx-join-look.test.ts
 */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { docxToMarkdown } from '../src/react/file/text'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, listParts, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { load } from './docx-table-harness'

const HEAD = '<w:pStyle w:val="H1"/>'
const QUOTE = '<w:pStyle w:val="Q"/>'
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
const MID = '<w:jc w:val="center"/>'
const PAGE = '<w:pageBreakBefore/>'
const SECT = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
const by = 'w:id="9" w:author="Zed" w:date="2024-01-01T00:00:00Z"'
type Kind = 'ins' | 'del'
const T = (text: string, tag = 't') => `<w:r><w:${tag} xml:space="preserve">${text}</w:${tag}></w:r>`
/** a piece of text, suggested to be put in or taken out where `k` says so */
const r = (text: string, k?: Kind) => (k ? `<w:${k} ${by}>${T(text, k === 'del' ? 'delText' : 't')}</w:${k}>` : T(text))
/** a paragraph; `k`: its mark is a change */
const p = (text: string, pPr = '', k?: Kind) => {
  const pr = pPr + (k ? `<w:rPr><w:${k} ${by}/></w:rPr>` : '')
  return `<w:p>${pr && `<w:pPr>${pr.replace(SECT, '')}${pr.includes(SECT) ? SECT : ''}</w:pPr>`}${text.startsWith('<') || !text ? text : r(text)}</w:p>`
}
const table = (inner: string, k?: Kind) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${k ? `<w:trPr><w:${k} ${by}/></w:trPr>` : ''}<w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`
const PARTS: DocxParts = {
  ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'),
  styles:
    '<w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:next w:val="N"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Q"><w:name w:val="Quote"/><w:rPr><w:i/></w:rPr></w:style>',
}

/** a paragraph: H a heading, Q a quote, * an item, ~ centered, ^ a page starts there; its text, + and - what is suggested, ¶ its mark. A table in brackets */
const look = (b: Block): string => {
  if (b.t === 'tbl') return `[${b.rows.map((x) => (x.tc ? x.tc.k : '') + x.cells.map((c) => c.blocks.map(look).join('/')).join(',')).join(';')}]`
  if (b.t !== 'p') return `<${b.t}>`
  const kind = `${b.sid === 'H1' ? 'H' : b.sid === 'Q' ? 'Q' : ''}${b.marker ? '*' : ''}${b.ps.align === 'center' ? '~' : ''}${b.pb ? '^' : ''}`
  let text = ''
  let last = ''
  for (const x of b.runs) {
    const k = x.tc ? { ins: '+', del: '-' }[x.tc.k] : ''
    const s = x.t === 'text' ? `${k}${x.s.b ? 'b' : ''}${x.s.i ? 'i' : ''}` : k
    text += (s !== last ? `{${s}}` : '') + (x.t === 'text' ? x.text : '?')
    last = s
  }
  return `${kind} ${text}${b.end ? `¶${b.end.k}` : ''}`
}
const shape = (blocks: Block[]) => blocks.map(look)
const plain = (list: string[]) => list.map((x) => x.replace(/\{[-+bi]*\}/g, ''))
const room = async (body: string) => {
  const it = await docxRoom(body, shape, PARTS)
  for (const c of [it.a, it.b]) {
    c.ed.input.sel = () => c.ed.input.lastSel
    c.ed.input.readSel = () => null
  }
  const shows = async () => {
    const now = (await it.shows()) as string[]
    const [x, y] = [it.a, it.b].map((c) => docxToMarkdown(c.blocks))
    expect(y).toBe(x)
    return now
  }
  return { ...it, shows }
}
type Copy = Awaited<ReturnType<typeof room>>['a']
const caret = (pa: string, o: number): Sel => ({ a: { pa, o }, f: { pa, o } })
const sel = (pa: string, a: number, end: string, b: number): Sel => ({ a: { pa, o: a }, f: { pa: end, o: b } })
const at = (c: Copy, s: Sel) => (c.ed.input.lastSel = s)
/** the steps `act` in either order, as the room gets them */
const orders = <X>(x: X, y: X): [string, X[]][] => [['', [x, y]], [', the other way round', [y, x]]]

/** name, what is there with a mark that goes, and what is left */
const CASES: [string, (k: Kind) => string, string][] = [
  ['a heading and text', (k) => p('Head', HEAD, k) + p('plain'), ' Headplain'],
  ['text and a heading', (k) => p('plain', '', k) + p('Head', HEAD), 'H plainHead'],
  ['an item and a centered line', (k) => p('one', ITEM, k) + p('mid', MID), '~ onemid'],
  ['a line and an item', (k) => p('one', '', k) + p('two', ITEM), '* onetwo'],
  ['a chain of them', (k) => p('a', HEAD, k) + p('b', ITEM, k) + p('c', QUOTE), 'Q abc'],
  ['a line that goes whole, before a heading', (k) => p(r('gone', k), MID, k) + p('Head', HEAD), 'H Head'],
  ['the end of a section', (k) => p('Head', HEAD + SECT, k) + p('plain'), ' Headplain'],
  ['over a table that goes', (k) => p('Head', HEAD, k) + table(p(r('c', k), '', k), k) + p('plain'), ' Headplain'],
  ['all of both, over the end of a section', (k) => p(r('one', k), HEAD + SECT, k) + p(r('two', k), MID), '~ '],
  ['all of both, over a table that goes', (k) => p(r('one', k), HEAD, k) + table(p(r('c', k), '', k), k) + p(r('two', k), MID), '~ '],
  ['one with a page break in it', (k) => p(`${T('one')}<w:r><w:br w:type="page"/></w:r>${T('two')}`, HEAD, k) + p('next', MID), '~ one|~^ twonext'],
]

describe('Accept all, Reject all: Undo and Redo, both copies, the saved file, the text download', () => {
  for (const [name, body, want] of CASES)
    for (const accept of [true, false])
      test(`${name}, ${accept ? 'a deletion accepted' : 'an insertion rejected'}`, async () => {
        const { a, b, shows } = await room(p('first') + body(accept ? 'del' : 'ins') + p('last'))
        const was = await shows()
        const text = docxToMarkdown(a.blocks)
        const done = await a.ed.reviewAll(accept)
        expect(done.left).toBe(0)
        const now = await shows()
        expect(plain(now).join('|')).toBe(` first|${want}| last`)
        // (the download reads what is suggested to go as gone, and nothing is bold for having been a heading)
        if (accept) expect(text).not.toContain('**')
        // (a section's end stands between the two there; the italics of a style are not looked at)
        if (accept && !name.includes('section')) expect(docxToMarkdown(b.blocks).replace(/\*|<\/?em>/g, '')).toBe(text.replace(/\*|<\/?em>/g, ''))
        a.ed.undo()
        expect(await shows()).toEqual(was)
        a.ed.redo()
        expect(await shows()).toEqual(now)
      })

  test('of a selection: the paragraphs in it, and no others', async () => {
    const { a, shows } = await room(p('one', HEAD, 'del') + p('two', ITEM) + p('three', HEAD, 'del') + p('four', QUOTE) + p('last'))
    const was = await shows()
    at(a, sel('0', 0, '1', 3))
    a.ed.review(true)
    const now = await shows()
    expect(plain(now)).toEqual(['* onetwo', 'H three¶del', 'Q four', ' last'])
    a.ed.undo()
    expect(await shows()).toEqual(was)
    a.ed.redo()
    expect(await shows()).toEqual(now)
  })
})

describe('what is suggested outside of the changes there were when it was asked for', () => {
  // Bob's suggestion comes before the review, which was asked for without a connection
  test('a paragraph joined to the second one stays a suggestion, and decided later the look is that of the two', async () => {
    const { a, b, shows } = await room(p('one', HEAD, 'del') + p('two', ITEM) + p('three', QUOTE) + p('last'))
    a.line.drop()
    void a.ed.reviewAll(true)
    b.ed.setTracking(true)
    opDelete(b.ed, at(b, sel('1', 1, '2', 2)))
    await Bun.sleep(5)
    a.line.connect()
    const now = await shows()
    expect(plain(now)).toEqual(['* onetwo¶del', '* three', ' last'])
    await b.ed.reviewAll(true)
    expect(plain(await shows())).toEqual(['* onetree', ' last'])
  })

  test('text put in the second one of two that were written as a suggestion: it stays, in the look of the first', async () => {
    const { a, b, shows } = await room(p('Head', HEAD, 'ins') + p(r('new', 'ins')) + p('last'))
    a.line.drop()
    void a.ed.reviewAll(false)
    b.ed.setTracking(true)
    opInsert(b.ed, at(b, caret('1', 3)), 'er')
    await Bun.sleep(5)
    a.line.connect()
    expect(plain(await shows())).toEqual(['H Header', ' last'])
  })
})

describe('two at the same moment', () => {
  const body = p('first') + p('Head', HEAD, 'del') + p('plain') + p('One', ITEM, 'ins') + p('two', QUOTE) + p('last')
  for (const [how, [x, y]] of orders(true, false))
    test(`Accept all by one, Reject all by the other${how}: the first decides, and both look the same`, async () => {
      const { a, b, shows } = await room(body)
      const was = await shows()
      const all = [(x ? a : b).ed.reviewAll(x), (y ? a : b).ed.reviewAll(y)]
      const now = await shows()
      await Promise.all(all)
      expect(plain(now)).toEqual(x ? [' first', ' Headplain', '* One', 'Q two', ' last'] : [' first', 'H Head', ' plain', 'Q Onetwo', ' last'])
      ;(x ? a : b).ed.undo()
      expect(await shows()).toEqual(was)
      ;(x ? a : b).ed.redo()
      expect(await shows()).toEqual(now)
    })

  /** what the other does, and what is there then; [Accept all, Reject all] */
  const OTHER: [string, (c: Copy) => unknown, (accept: boolean) => RegExp][] = [
    ['types at the end of the second one', (c) => opInsert(c.ed, at(c, caret('2', 5)), '!'), (yes) => (yes ? /\| Headplain!\|/ : /\|H Head\| plain!\|/)],
    ['types in the first one', (c) => opInsert(c.ed, at(c, caret('1', 2)), 'xx'), (yes) => (yes ? /\| Hexxadplain\|/ : /\|H Hexxad\| plain\|/)],
    ['types at the start of the second one', (c) => opInsert(c.ed, at(c, caret('2', 0)), '>'), (yes) => (yes ? /\| Head>plain\|/ : /\|H Head\| >plain\|/)],
    ['ends the second one with Enter', (c) => opEnter(c.ed, at(c, caret('2', 2))), (yes) => (yes ? /\| Headpl\| ain\|/ : /\|H Head\| pl\| ain\|/)],
    ['accepts the one change', (c) => (at(c, caret('1', 4)), c.ed.review(true)), () => /\| Headplain\|/],
    ['gives the second one a style', (c) => (at(c, caret('2', 1)), c.ed.setPara({ style: 'Q' })), (yes) => (yes ? /\|Q? Headplain\|/ : /\|H Head\|Q plain\|/)],
  ]
  for (const [what, act, want] of OTHER)
    for (const accept of [true, false])
      for (const first of [0, 1])
        test(`${accept ? 'Accept' : 'Reject'} all, the other ${what}${first ? ' first' : ''}`, async () => {
          const { a, b, shows } = await room(body)
          const steps = [() => a.ed.reviewAll(accept), () => act(b)]
          const all = [first, 1 - first].map((k) => steps[k]())
          const now = await shows()
          await Promise.all(all)
          expect(plain(now).join('|')).toMatch(want(accept))
          expect(plain(now).join('|')).toMatch(accept ? /\|\* One\|Q two\| last$/ : /\|Q Onetwo\| last$/)
          a.ed.undo()
          await shows()
          a.ed.redo()
          expect(await shows()).toEqual(now)
        })

  // (nothing is left of the first one behind its page break, and it is still the one the other types in)
  for (const first of [0, 1])
    test(`Accept all, the other types before the page break of the first one${first ? ' first' : ''}`, async () => {
      const { a, b, shows } = await room(p(`${T('one')}<w:r><w:br w:type="page"/></w:r>${r('two', 'del')}`, HEAD, 'del') + p('next', MID) + p('last'))
      const steps = [() => void a.ed.reviewAll(true), () => (opInsert(b.ed, at(b, caret('0', 1)), 'x'), opInsert(b.ed, at(b, caret('0', 2)), 'y'))]
      for (const k of [first, 1 - first]) steps[k]()
      expect(plain(await shows())).toEqual(['~ oxyne', '~^ next', ' last'])
    })

  for (const first of [0, 1])
    test(`Accept all of a line deleted whole, the other types in the next one${first ? ' first' : ''}`, async () => {
      const { a, b, shows } = await room(p(r('gone', 'del'), HEAD, 'del') + p('next', MID) + p('last'))
      const steps = [() => void a.ed.reviewAll(true), () => (opInsert(b.ed, at(b, caret('1', 4)), 'x'), opInsert(b.ed, at(b, caret('1', 5)), 'y'))]
      for (const k of [first, 1 - first]) steps[k]()
      const now = await shows()
      expect(plain(now)).toEqual(['~ nextxy', ' last'])
      a.ed.undo()
      expect(plain(await shows())).toEqual(['H gone¶del', '~ nextxy', ' last'])
      a.ed.redo()
      expect(await shows()).toEqual(now)
    })

  for (const first of [0, 1])
    test(`a move accepted, the other types in the paragraph after it${first ? ' first' : ''}: undone, that stays`, async () => {
      const moved = (k: 'From' | 'To', id: number) =>
        `<w:move${k}RangeStart w:id="${id}" w:author="Zed" w:date="2024-01-01T00:00:00Z" w:name="m"/><w:p><w:pPr>${HEAD}<w:rPr><w:move${k} ${by}/></w:rPr></w:pPr><w:move${k} ${by}>${T('moved')}</w:move${k}></w:p><w:move${k}RangeEnd w:id="${id}"/>`
      const { a, b, shows } = await room(p('first') + moved('From', 901) + p('mid') + moved('To', 902) + p('after', MID) + p('last'))
      at(a, caret('3', 2))
      const steps = [() => a.ed.review(true), () => (opInsert(b.ed, at(b, caret('4', 5)), 'x'), opInsert(b.ed, at(b, caret('4', 6)), 'y'))]
      steps[first]()
      if (first) await shows()
      steps[1 - first]()
      expect(plain(await shows())).toEqual([' first', ' mid', 'H moved', '~ afterxy', ' last'])
      a.ed.undo()
      expect(plain(await shows())).toEqual([' first', 'H moved¶del', ' mid', 'H moved¶ins', '~ afterxy', ' last'])
    })

  for (const first of [0, 1])
    test(`Accept all, the other joins the two with Backspace${first ? ' first' : ''}: one paragraph, all of its text once`, async () => {
      const { a, b, shows } = await room(body)
      const steps = [() => void a.ed.reviewAll(true), () => opBackspace(b.ed, at(b, caret('2', 0)))]
      for (const k of [first, 1 - first]) steps[k]()
      expect(plain(await shows()).join('|')).toMatch(/^ first\|H? Headplain\|\* One\|Q two\| last$/)
    })
})

/** a repeatable random number below `n` */
const dice = (seed: number) => (n: number) => {
  seed = (Math.imul(seed ^ (seed >>> 15), 0x2c1b3c6d) + 0x9e3779b9) | 0
  return ((seed ^ (seed >>> 13)) >>> 0) % n
}
const KINDS = ['', '', HEAD, QUOTE, ITEM, MID, PAGE]
/** a document with changes of every kind in it, never a mark that goes before a table that stays at the very end */
function made(of: (n: number) => number): string {
  const kind = (): Kind | undefined => [undefined, undefined, 'ins', 'del'][of(4)] as Kind | undefined
  const line = (i: number, section = false) => {
    const text = of(6) ? r(`t${i}`, kind()) + (of(3) ? '' : r('red', kind())) + (of(8) ? '' : '<w:r><w:br w:type="page"/></w:r>' + r('after', kind())) : ''
    return p(text, KINDS[of(KINDS.length)] + (section ? SECT : ''), kind())
  }
  const body = Array.from({ length: 4 + of(5) }, (_, i) => (!i || of(6) ? line(i, !of(12)) : table(line(i) + line(i + 10) + p('c'), kind()))).join('')
  return body + p('end')
}
const seeds = () => Array.from({ length: Number(process.env.SEEDS ?? 15) }, (_, i) => i + Number(process.env.FROM ?? 1))

test('made-up documents: Accept all and Reject all in a room leave what the same command leaves alone', async () => {
  for (const seed of seeds()) {
    const of = dice(seed)
    const body = made(of)
    for (const accept of [true, false]) {
      const alone = await load(await bareDocx(body, PARTS))
      alone.ed.input.sel = () => alone.ed.input.lastSel
      await alone.ed.reviewAll(accept)
      await alone.settle()
      const want = shape(alone.blocks)
      const { a, shows } = await room(body)
      const was = await shows()
      await a.ed.reviewAll(accept)
      expect([seed, accept, ...(await shows())]).toEqual([seed, accept, ...want])
      a.ed.undo()
      expect([seed, accept, ...(await shows())]).toEqual([seed, accept, ...was])
      a.ed.redo()
      expect([seed, accept, ...(await shows())]).toEqual([seed, accept, ...want])
      alone.close()
    }
  }
}, 600_000)

test('made-up documents, two who write, join, decide and take back, on and off line: the copies, the files and the texts are the same', async () => {
  for (const seed of seeds()) {
    const of = dice(seed + 7000)
    const { a, b, shows } = await room(made(of))
    const steps: string[] = []
    const act = (c: Copy) => {
      const tops = c.blocks.flatMap((_, i) => (c.ed.para(String(i)) ? [String(i)] : []))
      const [i, j] = [of(tops.length), of(tops.length)].sort((x, y) => x - y)
      const len = (pa: string) => (c.ed.para(pa) as Paragraph).runs.reduce((n, x) => n + (x.t === 'text' ? x.text.length : 1), 0)
      const [x, y] = [of(len(tops[i]) + 1), of(len(tops[j]) + 1)]
      const s = i === j ? sel(tops[i], Math.min(x, y), tops[i], Math.max(x, y)) : sel(tops[i], x, tops[j], y)
      const how = of(11)
      steps.push(`${c === a ? 'Ann' : 'Bob'} ${how} ${JSON.stringify(s)}`)
      ;[
        () => void c.ed.reviewAll(true),
        () => void c.ed.reviewAll(false),
        () => (at(c, s), c.ed.review(!!of(2))),
        () => opInsert(c.ed, at(c, { a: s.a, f: s.a }), 'w'),
        () => opEnter(c.ed, at(c, { a: s.f, f: s.f })),
        () => opBackspace(c.ed, at(c, caret(tops[j], 0))),
        () => opDeleteForward(c.ed, at(c, caret(tops[i], len(tops[i])))),
        () => opDelete(c.ed, at(c, s)),
        () => c.ed.setTracking(!c.ed.tracking),
        () => c.ed.undo(),
        () => c.ed.redo(),
      ][how]()
    }
    for (let k = 0; k < 6; k++) {
      const off = of(3) ? undefined : [a, b][of(2)]
      off?.line.drop()
      for (let n = 1 + of(3); n; n--) act([a, b][of(2)])
      if (of(2)) await Bun.sleep(1)
      off?.line.connect()
      if (of(3)) continue
      try {
        await shows()
      } catch (e) {
        throw new Error(`seed ${seed}\n${steps.join('\n')}\n${(e as Error).message}`)
      }
    }
    try {
      await shows()
    } catch (e) {
      throw new Error(`seed ${seed}\n${steps.join('\n')}\n${(e as Error).message}`)
    }
  }
}, 600_000)
