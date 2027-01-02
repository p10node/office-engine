/**
 * Paragraphs joined with Track changes on: the second one looks as the first at once, as a tracked change of its
 * properties (w:pPrChange), so that Accept keeps the look of the first and Reject gives back its own, here and in Word
 * (#1533). What is expected of each edit is what Word writes for it.
 * More of the made-up documents: SEEDS=500 bun test test/docx-track-join-look.test.ts
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, listParts, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { load } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>
const open: Doc[] = []
afterEach(() => open.splice(0).forEach((d) => d.close()))

const HEAD = '<w:pStyle w:val="H1"/>'
const QUOTE = '<w:pStyle w:val="Q"/>'
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
const MID = '<w:jc w:val="center"/>'
const PAGE = '<w:pageBreakBefore/>'
const r = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (text: string, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${text.startsWith('<') || !text ? text : r(text)}</w:p>`
const cell = (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`
const PARTS: DocxParts = {
  ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'),
  styles:
    '<w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:next w:val="N"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Q"><w:name w:val="Quote"/><w:rPr><w:i/></w:rPr></w:style>',
}

/** a paragraph: H a heading, Q a quote, * an item, ~ centered, ^ a page starts there; its text, - what is deleted, + what came in; ¶ its mark. A table in brackets */
const look = (b: Block): string => {
  if (b.t === 'tbl') return `[${b.rows.map((x) => x.cells.map((c) => c.blocks.map(look).join('/')).join(',')).join(';')}]`
  if (b.t !== 'p') return `<${b.t}>`
  const kind = `${b.sid === 'H1' ? 'H' : b.sid === 'Q' ? 'Q' : ''}${b.marker ? '*' : ''}${b.ps.align === 'center' ? '~' : ''}${b.pb ? '^' : ''}`
  let [text, last] = ['', '']
  for (const x of b.runs) {
    const k = x.tc ? { ins: '+', del: '-' }[x.tc.k] : ''
    text += (k !== last ? `{${k}}` : '') + (x.t === 'text' ? x.text : '?')
    last = k
  }
  return `${kind} ${text}${b.end ? `¶${b.end.k}` : ''}`
}
const looks = (d: { blocks: Block[] }) => d.blocks.map(look)
const plain = (list: string[]) => list.map((x) => x.replace(/\{[-+]?\}/g, ''))

async function file(body: string): Promise<Doc> {
  const d = await load(await bareDocx(body, PARTS))
  return ready(d)
}
function ready(d: Doc): Doc {
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  d.ed.setTracking(true)
  open.push(d)
  return d
}
const sel = (pa: string, a: number, end = pa, b = a): Sel => ({ a: { pa, o: a }, f: { pa: end, o: b } })
type Act = (d: Pick<Doc, 'ed'>) => void
const at = (d: Pick<Doc, 'ed'>, s: Sel) => (d.ed.input.lastSel = s)
const cut = (...s: [string, number, string, number]): Act => (d) => opDelete(d.ed, at(d, sel(...s)))
const typed = (text: string, ...s: [string, number, string, number]): Act => (d) => opInsert(d.ed, at(d, sel(...s)), text)
const enter = (pa: string, o: number): Act => (d) => opEnter(d.ed, at(d, sel(pa, o)))
const back = (pa: string): Act => (d) => opBackspace(d.ed, at(d, sel(pa, 0)))
const del = (pa: string, o: number): Act => (d) => opDeleteForward(d.ed, at(d, sel(pa, o)))
/** the changes at a paragraph mark (with the caret on it) decided, and nothing else */
const decide = (accept: boolean, pa: string, o: number, end = shift(pa)): Act => (d) => (at(d, sel(pa, o, end, 0)), void d.ed.review(accept))
const shift = (pa: string) => pa.replace(/\d+$/, (n) => String(+n + 1))
/** the properties of the paragraphs of a file, without the look of their marks; [what they were before a change] */
const props = async (d: Doc) => {
  const xml = (await d.xml()).replace(/<w:pPrChange[^>]*><w:pPr(?:\/>|>(.*?)<\/w:pPr>)<\/w:pPrChange>/g, (_, was = '') => `[${was}]`)
  return [...xml.matchAll(/<w:p(?: [^>]*)?>(?:<w:pPr>(.*?)<\/w:pPr>)?/g)].map((m) => (m[1] ?? '').replace(/<w:rPr>.*?<\/w:rPr>/g, ''))
}
const was = (pPr: string) => `[${pPr}]`

/** `act` on `d` shows `want`, the file read again too, and so again after Undo and Redo */
async function does(d: Doc, act: Act, want: string[]) {
  const before = looks(d)
  const same = async (what: string[]) => {
    await d.settle()
    expect(looks(d)).toEqual(what)
    const again = await d.reopen()
    expect(looks(again)).toEqual(what)
    again.close()
  }
  act(d)
  // (what is drawn at once is what the file says then)
  expect(looks(d)).toEqual(want)
  await same(want)
  while (d.ed.canUndo) d.ed.undo()
  await same(before)
  while (d.ed.canRedo) d.ed.redo()
  await same(want)
}
/** what is left of `d` once all is decided, here and by who opens the file */
async function decided(d: Doc, accept: boolean) {
  const again = ready(await d.reopen())
  const out: string[][] = []
  for (const x of [d, again]) {
    const done = await x.ed.reviewAll(accept)
    await x.settle()
    expect(done.left).toBe(0)
    expect(await x.xml()).not.toMatch(/pPrChange|<w:(ins|del)\b/)
    out.push(looks(x))
  }
  expect(out[1]).toEqual(out[0])
  return out[0]
}

const EDITS: [string, Act, string][] = [
  ['Backspace at the start of the second', back('1'), 'OneTwo'],
  ['Delete at the end of the first', del('0', 3), 'OneTwo'],
  ['deleted from inside the first into the second', cut('0', 1, '1', 1), 'Owo'],
  ['typed over that', typed('Z', '0', 1, '1', 1), 'OZwo'],
  ['deleted from inside the first to the end of the second', cut('0', 1, '1', 3), 'O'],
]
const PAIRS: [string, string, string, string][] = [
  ['a heading and text', HEAD, '', 'H'],
  ['text and a heading', '', HEAD, ''],
  ['an item and text', ITEM, '', '*'],
  ['a centered line and an item', MID, ITEM, '~'],
  ['a centered line and a quote', MID, QUOTE, '~'],
  ['a quote and a centered heading', QUOTE, HEAD + MID, 'Q'],
  ['a heading that begins a page, and text', HEAD + PAGE, '', 'H^'],
]

describe('two paragraphs joined as a change: both look as the first; accepted it is so, rejected each is as it was', () => {
  for (const [pair, a, b, kind] of PAIRS)
    for (const [edit, act, left] of EDITS)
      // (Backspace takes the number of an item first)
      if (b !== ITEM || !edit.startsWith('Backspace')) test(`${pair}, ${edit}`, async () => {
        const body = p('One', a) + p('Two', b) + p('last')
        const d = await file(body)
        const before = looks(d)
        act(d)
        const drawn = looks(d)
        await d.settle()
        const now = looks(d)
        expect(drawn).toEqual(now)
        expect(now.map((x) => x.split(' ')[0])).toEqual([kind, kind, ''])
        expect((await props(d))[1]).toBe(a + was(b))
        expect(d.ed.changeCount() > 0 && !(await d.ed.changesElsewhere())).toBe(true)
        while (d.ed.canUndo) d.ed.undo()
        await d.settle()
        expect(looks(d)).toEqual(before)
        expect((await props(d)).slice(0, 2)).toEqual([a, b])
        while (d.ed.canRedo) d.ed.redo()
        await d.settle()
        expect(looks(d)).toEqual(now)
        const rejected = ready(await d.reopen())
        expect(looks(rejected)).toEqual(now)
        expect(await decided(rejected, false)).toEqual(before)
        expect(await decided(d, true)).toEqual([`${kind} ${left}`, ' last'])
        // (and taken back, they are changes again)
        d.ed.undo()
        await d.settle()
        expect(looks(d)).toEqual(now)
      })

  test.each<[string, string, Act, string[]]>([
    ['from the start of the first', p('One', HEAD) + p('Two', MID), cut('0', 0, '1', 1), ['H {-}One¶del', '~ {-}T{}wo']],
    ['an empty line before it', p('', HEAD) + p('Two', MID), back('1'), ['H ¶del', '~ Two']],
    ['from the start of one behind another', p('Zero', QUOTE) + p('One', HEAD) + p('Two', MID), cut('1', 0, '2', 1), ['Q Zero', 'H {-}One¶del', '~ {-}T{}wo']],
    ['two that look the same', p('One', HEAD) + p('Two', HEAD), back('1'), ['H One¶del', 'H Two']],
  ])('nothing of the first is left, or nothing to give: %s', async (_, body, act, want) => {
    const d = await file(body + p('last'))
    await does(d, act, [...want, ' last'])
    expect(await d.xml()).not.toContain('pPrChange')
  })
})

describe('more than two', () => {
  const body = p('one', HEAD) + p('two') + p('three', MID) + p('last')
  const wants: [string, Act][] = [
    ['one selection', cut('0', 1, '2', 1)],
    ['from the first on', (d) => (back('1')(d), back('2')(d))],
    ['from the last on', (d) => (back('2')(d), back('1')(d))],
  ]
  for (const [name, act] of wants)
    test(`${name}: the look of the first, and each its own again`, async () => {
      const d = await file(body)
      const before = looks(d)
      act(d)
      await d.settle()
      expect(looks(d)[2]).toMatch(/^H /)
      expect((await props(d))[2]).toBe(HEAD + was(MID))
      const again = ready(await d.reopen())
      expect(await decided(again, false)).toEqual(before)
      expect((await decided(d, true)).map((x) => x.split(' ')[0])).toEqual(['H', ''])
    })

  for (const reopened of [false, true])
    test(`one of the marks decided and not the other${reopened ? ', in the file read again' : ''}`, async () => {
      const at0 = async () => {
        let d = await file(body)
        back('1')(d)
        back('2')(d)
        await d.settle()
        if (reopened) d = ready(await d.reopen())
        return d
      }
      const then = async (act: Act, want: string[]) => {
        const d = await at0()
        const before = looks(d)
        act(d)
        await d.settle()
        expect(looks(d)).toEqual(want)
        d.ed.undo()
        await d.settle()
        expect(looks(d)).toEqual(before)
        d.ed.redo()
        await d.settle()
        expect(looks(d)).toEqual(want)
        return d
      }
      expect(looks(await at0())).toEqual(['H one¶del', 'H two¶del', 'H three', ' last'])
      let d = await then(decide(false, '0', 3), ['H one', ' two¶del', ' three', ' last'])
      expect(await decided(d, false)).toEqual(['H one', ' two', '~ three', ' last'])
      d = await then(decide(false, '1', 3), ['H one¶del', 'H two', '~ three', ' last'])
      expect(await decided(d, true)).toEqual(['H onetwo', '~ three', ' last'])
      d = await then(decide(true, '0', 3), ['H onetwo¶del', 'H three', ' last'])
      expect(await decided(d, false)).toEqual(['H onetwo', '~ three', ' last'])
      d = await then(decide(true, '1', 3), ['H one¶del', 'H twothree', ' last'])
      expect(await decided(d, true)).toEqual(['H onetwothree', ' last'])
    })
})

test('three, and the third looks as the first: no change of its look is left', async () => {
  const d = await file(p('one', HEAD) + p('two') + p('three', HEAD) + p('last'))
  await does(d, (d) => (back('2')(d), back('1')(d)), ['H one¶del', 'H two¶del', 'H three', ' last'])
  expect((await props(d)).slice(0, 3)).toEqual([HEAD, HEAD + was(''), HEAD])
  expect(await decided(d, false)).toEqual(['H one', ' two', 'H three', ' last'])
})

describe('one change of one person', () => {
  for (const reopened of [false, true])
    for (const accept of [true, false])
      test(`${accept ? 'accepted' : 'rejected'} at the mark, nothing of it is left${reopened ? ', in the file read again' : ''}`, async () => {
        let d = await file(p('One', HEAD) + p('Two', MID) + p('last'))
        back('1')(d)
        await d.settle()
        if (reopened) d = ready(await d.reopen())
        expect(d.ed.changeCount()).toBe(1)
        expect(await d.client.call('docx.changes', true)).toMatchObject({ all: 1 })
        decide(accept, '0', 3)(d)
        await d.settle()
        const want = accept ? ['H OneTwo', ' last'] : ['H One', '~ Two', ' last']
        expect(looks(d)).toEqual(want)
        expect((await props(d)).slice(0, 2)).toEqual(accept ? [HEAD, ''] : [HEAD, MID])
        // (another change of the file decided after it says nothing of this one)
        expect((await d.ed.reviewAll(!accept)).left).toBe(0)
        await d.settle()
        expect(looks(d)).toEqual(want)
      })

  test('the changes of two people: what is left once one is accepted is one change of the other', async () => {
    let d = await file(p('One', HEAD) + p('two') + p('three', MID) + p('last'))
    back('1')(d)
    d.ed.author = () => 'Bob'
    back('2')(d)
    await d.settle()
    expect(looks(d)).toEqual(['H One¶del', 'H two¶del', 'H three', ' last'])
    decide(true, '1', 3)(d)
    await d.settle()
    d = ready(await d.reopen())
    expect(looks(d)).toEqual(['H One¶del', 'H twothree', ' last'])
    expect(await d.client.call('docx.changes', true)).toMatchObject({ all: 1 })
    decide(false, '0', 3)(d)
    await d.settle()
    expect((await props(d)).slice(0, 2)).toEqual([HEAD, MID])
  })

  test('a format somebody gave the first one in the file is a change still when the marks after it are accepted', async () => {
    const by = 'w:id="7" w:author="Ann" w:date="2024-01-01T00:00:00Z"'
    let d = await file(p('zero', `${QUOTE}<w:pPrChange ${by}><w:pPr>${MID}</w:pPr></w:pPrChange>`) + p('One', HEAD) + p('Two', MID) + p('last'))
    back('2')(d)
    await d.settle()
    d = ready(await d.reopen())
    back('1')(d)
    await d.settle()
    expect(looks(d)).toEqual(['Q zero¶del', 'Q One¶del', 'Q Two', ' last'])
    decide(true, '1', 3)(d)
    decide(true, '0', 4)(d)
    await d.settle()
    expect((await props(d))[0]).toBe(QUOTE + was(MID))
  })

  test('a format somebody gave the second one in the file is not a part of it', async () => {
    const by = 'w:id="7" w:author="Ann" w:date="2024-01-01T00:00:00Z"'
    const body = p('One', `${HEAD}<w:rPr><w:del w:id="9" w:author="Bob" w:date="2024-01-01T00:00:00Z"/></w:rPr>`) + p('Two', `${MID}<w:pPrChange ${by}><w:pPr>${QUOTE}</w:pPr></w:pPrChange>`) + p('last')
    const d = await file(body)
    decide(false, '0', 3)(d)
    await d.settle()
    expect(looks(d)).toEqual(['H One', '~ Two', ' last'])
    expect(await d.ed.changesElsewhere()).toBe(true)
    // (joined here since, it is as Ann found it once all is rejected)
    back('1')(d)
    await d.settle()
    expect((await props(d))[1]).toBe(HEAD + was(QUOTE))
    expect(await decided(d, false)).toEqual(['H One', 'Q Two', ' last'])
  })

  const gone = (who: string, time = '10') => `<w:rPr><w:del w:id="9" w:author="${who}" w:date="2024-01-01T${time}:00:00Z"/></w:rPr>`
  const given = (who: string, time = '10') => `${HEAD}<w:pPrChange w:id="7" w:author="${who}" w:date="2024-01-01T${time}:00:00Z"><w:pPr>${MID}</w:pPr></w:pPrChange>`
  test.each([
    ['of the same time', p('One', HEAD + gone('Ann')) + p('Two', given('Ann')), 1, ['H One', '~ Two']],
    ['of another time', p('One', HEAD + gone('Ann')) + p('Two', given('Ann', '11')), 2, ['H One', 'H Two']],
    ['of somebody else', p('One', HEAD + gone('Ann')) + p('Two', given('Bob')), 2, ['H One', 'H Two']],
  ])('a changed look in the file after a deleted mark, %s', async (_, body, count, want) => {
    const d = await file(body + p('last'))
    expect(await d.client.call('docx.changes', true)).toMatchObject({ all: count })
    decide(false, '0', 3)(d)
    await d.settle()
    expect(looks(d)).toEqual([...want, ' last'])
  })

  test('nor is one of the paragraph after that, of the same person and time', async () => {
    const d = await file(p('One', HEAD + gone('Ann')) + p('Two', given('Ann')) + p('Three', given('Ann')) + p('last'))
    decide(false, '0', 3)(d)
    await d.settle()
    expect(looks(d)).toEqual(['H One', '~ Two', 'H Three', ' last'])
  })

  test('nor is it a part of one a table stands behind', async () => {
    const d = await file(p('One', HEAD + gone('Ann')) + cell(p('c')) + p('Two', given('Ann')) + p('last'))
    expect(await d.client.call('docx.changes', true)).toMatchObject({ all: 2 })
  })

  test('text deleted over a mark that was deleted before: the look behind it is not changed with it', async () => {
    const d = await file(p('One', HEAD + gone('Ann')) + p('Two', MID) + p('last'))
    await does(d, cut('0', 1, '1', 1), ['H O{-}ne¶del', '~ {-}T{}wo', ' last'])
    expect(await d.xml()).not.toContain('pPrChange')
  })

  test('its own bookmark, page break and mark stay with the second one', async () => {
    const d = await file(p('One', HEAD) + p(`<w:bookmarkStart w:id="4" w:name="here"/>${r('Two')}<w:bookmarkEnd w:id="4"/><w:r><w:br w:type="page"/></w:r>${r('more')}`, `${MID}<w:rPr><w:i/></w:rPr>`) + p('last'))
    const before = await d.xml()
    await does(d, back('1'), ['H One¶del', 'H Two', 'H^ more', ' last'])
    expect(await d.xml()).toContain(`<w:pPr>${HEAD}<w:rPr><w:i/></w:rPr><w:pPrChange`)
    expect(await decided(d, false)).toEqual(['H One', '~ Two', '~^ more', ' last'])
    expect(await d.xml()).toBe(before)
  })
})

describe('edited on', () => {
  test('Enter in the second one, saved and read again: two changes, and Enter alone rejected makes it one', async () => {
    let d = await file(p('One', HEAD) + p('Two', MID) + p('last'))
    back('1')(d)
    enter('1', 1)(d)
    await d.settle()
    d = ready(await d.reopen())
    expect(d.ed.changeCount()).toBe(2)
    decide(true, '0', 3)(d)
    await d.settle()
    expect(looks(d)).toEqual(['H OneT¶ins', 'H wo', ' last'])
    expect(await props(d)).toEqual([HEAD, HEAD, ''])
    expect(d.ed.changeCount()).toBe(1)
  })

  // (accepted it is as with Track changes off: one page starts, at the first of them)
  const rejected: Act = (d) => (at(d, sel('0', 1, '1', 0)), void d.ed.review(false))
  for (const second of [HEAD, QUOTE, HEAD + PAGE]) test.each<[string, Act[], string[]]>([
    ['joined, then Enter in the first', [back('1'), enter('0', 1)], ['H^ O', 'H neTwo']],
    ['Enter in the first, then joined', [enter('0', 1), back('2')], ['H^ O', 'H neTwo']],
    ['Enter in place of what is selected', [(d) => opEnter(d.ed, at(d, sel('0', 1, '1', 1)))], ['H^ O', 'H wo']],
    ['joined, Enter, and that taken back', [back('1'), enter('0', 1), back('1')], ['H^ OneTwo']],
    ['joined, Enter, and that rejected', [back('1'), enter('0', 1), rejected], ['H^ OneTwo']],
    ['Enter, joined, Enter rejected', [enter('0', 1), back('2'), rejected], ['H^ OneTwo']],
    ['three joined, then Enter in the first', [back('2'), back('1'), enter('0', 1)], ['H^ O', 'H neTwothree']],
  ])(`the page starts at the first one only, before ${second}: %s`, async (name, acts, want) => {
    const d = await file(p('One', HEAD + PAGE) + p('Two', second) + p('three', MID) + p('last'))
    const before = looks(d)
    for (const act of acts) {
      act(d)
      await d.settle()
    }
    const now = looks(d)
    const again = ready(await d.reopen())
    expect(looks(again)).toEqual(now)
    expect(await decided(again, true)).toEqual([...want, ...(name.startsWith('three') ? [] : ['~ three']), ' last'])
    expect(await decided(d, false)).toEqual(before)
    while (d.ed.canUndo) d.ed.undo()
    await d.settle()
    expect(looks(d)).toEqual(before)
  })

  test('Enter in the second one, and the first joined to one before it: all look as that', async () => {
    const d = await file(p('zero', QUOTE) + p('One', HEAD) + p('Two', MID) + p('last'))
    const before = looks(d)
    back('2')(d)
    enter('2', 1)(d)
    back('1')(d)
    await d.settle()
    expect(looks(d)).toEqual(['Q zero¶del', 'Q One¶del', 'Q T¶ins', 'Q wo', ' last'])
    expect(await decided(ready(await d.reopen()), true)).toEqual(['Q zeroOneT', 'Q wo', ' last'])
    expect(await decided(d, false)).toEqual(before)
  })

  test('a bookmark in it stays when the two are joined with Track changes off then', async () => {
    const d = await file(p('One', HEAD) + p(`<w:bookmarkStart w:id="4" w:name="here"/>${r('Two')}<w:bookmarkEnd w:id="4"/>`, MID) + p('last'))
    back('1')(d)
    await d.settle()
    d.ed.setTracking(false)
    back('1')(d)
    await d.settle()
    expect(looks(d)).toEqual(['H OneTwo', ' last'])
    expect(await d.xml()).toContain('w:name="here"')
  })

  test('the look of the mark of each stays its own: that of a line emptied', async () => {
    const d = await file(p('One', HEAD) + p('', MID) + p('last'))
    at(d, sel('1', 0))
    d.ed.toggle('i')
    typed('x', '1', 0, '1', 0)(d)
    opBackspace(d.ed, at(d, sel('1', 1)))
    const marks = async (x: Doc) => [...(await x.xml()).matchAll(/<w:pPr>(.*?)<\/w:pPr>(?=<\/w:p>|<w:r>)/g)].map((m) => m[1].replace(/<w:pPrChange.*/, '').includes('<w:i/>'))
    expect(await marks(d)).toEqual([false, true])
    back('1')(d)
    await d.settle()
    expect(looks(d)).toEqual(['H One¶del', 'H ', ' last'])
    expect(await marks(d)).toEqual([false, true])
    expect(await decided(d, false)).toEqual(['H One', '~ ', ' last'])
    expect(await marks(d)).toEqual([false, true])
  })

  test('Enter in the second one: both halves are as it was once the mark before is rejected, whatever is decided first', async () => {
    const make = async () => {
      const d = await file(p('One', HEAD) + p('Two', MID) + p('last'))
      back('1')(d)
      enter('1', 1)(d)
      await d.settle()
      expect(looks(d)).toEqual(['H One¶del', 'H T¶ins', 'H wo', ' last'])
      return d
    }
    expect(await decided(await make(), true)).toEqual(['H OneT', 'H wo', ' last'])
    expect(await decided(await make(), false)).toEqual(['H One', '~ Two', ' last'])
    const d = await make()
    decide(false, '0', 3)(d)
    await d.settle()
    expect(looks(d)).toEqual(['H One', '~ T¶ins', '~ wo', ' last'])
    const e = await make()
    decide(false, '1', 1)(e)
    await e.settle()
    expect(looks(e)).toEqual(['H One¶del', 'H Two', ' last'])
    expect(await decided(e, false)).toEqual(['H One', '~ Two', ' last'])
  })

  test('text put in after that Enter, and rejected alone: the line has the look of the first still', async () => {
    const d = await file(p('One', HEAD) + p('Two', MID) + p('last'))
    back('1')(d)
    enter('1', 1)(d)
    typed('x', '2', 2, '2', 2)(d)
    await d.settle()
    at(d, sel('2', 2, '2', 3))
    d.ed.review(false)
    await d.settle()
    expect(looks(d)).toEqual(['H One¶del', 'H T¶ins', 'H wo', ' last'])
    expect(await decided(d, false)).toEqual(['H One', '~ Two', ' last'])
  })

  for (const accept of [true, false])
    test(`a table put in between the two since: ${accept ? 'accepted' : 'rejected'}, the second one is as ${accept ? 'it looks' : 'it was'}`, async () => {
      const d = await file(p('One', HEAD) + p('Two', MID) + p('last'))
      back('1')(d)
      await d.settle()
      d.ed.setTracking(false)
      at(d, sel('0', 3))
      d.ed.insertTable(1, 1)
      await d.settle()
      expect(looks(d)).toEqual(['H One¶del', '[ ]', 'H Two', ' last'])
      expect(await decided(d, accept)).toEqual(['H One', '[ ]', accept ? 'H Two' : '~ Two', ' last'])
    })

  test('Enter first, and its first half joined then: Reject all gives one line, as it was', async () => {
    const d = await file(p('One') + p('Two', HEAD + PAGE) + p('last'))
    enter('1', 1)(d)
    back('1')(d)
    await d.settle()
    expect(looks(d)).toEqual([' One¶del', ' T¶ins', 'H wo', ' last'])
    const e = ready(await d.reopen())
    decide(false, '1', 1)(e)
    await e.settle()
    expect(looks(e)).toEqual([' One¶del', ' Two', ' last'])
    expect(await decided(e, false)).toEqual([' One', 'H^ Two', ' last'])
    expect(await decided(d, false)).toEqual([' One', 'H^ Two', ' last'])
  })

  test('so too where the first one starts a page, and it did not', async () => {
    const d = await file(p('One', HEAD + PAGE) + p('Two', MID) + p('last'))
    enter('1', 1)(d)
    back('1')(d)
    decide(false, '1', 1)(d)
    await d.settle()
    expect(looks(d)).toEqual(['H^ One¶del', 'H^ Two', ' last'])
    expect(await decided(d, false)).toEqual(['H^ One', '~ Two', ' last'])
  })

  test('two parts of it, a page break between: Enter in the second part, in the file read again', async () => {
    let d = await file(p('One', HEAD) + p(`${r('Two')}<w:r><w:br w:type="page"/></w:r>${r('more')}`, MID) + p('last'))
    back('1')(d)
    enter('2', 1)(d)
    await d.settle()
    expect(looks(d)).toEqual(['H One¶del', 'H Two', 'H^ m¶ins', 'H ore', ' last'])
    d = ready(await d.reopen())
    decide(false, '0', 3)(d)
    await d.settle()
    expect(looks(d)).toEqual(['H One', '~ Two', '~^ m¶ins', '~ ore', ' last'])
    expect(await decided(d, false)).toEqual(['H One', '~ Two', '~^ more', ' last'])
  })

  test('an item, in the file read again: joined to a line before both, it is one of that', async () => {
    let d = await file(p('zero') + p('One', HEAD) + p('Two', ITEM) + p('last'))
    cut('1', 1, '2', 1)(d)
    await d.settle()
    d = ready(await d.reopen())
    back('1')(d)
    await d.settle()
    expect(looks(d).map((x) => x.split(' ')[0])).toEqual(['', '', '', ''])
    expect((await props(d))[2]).toBe(was(ITEM))
    expect(await decided(d, false)).toEqual([' zero', 'H One', '* Two', ' last'])
  })

  test('the look of its mark and the end of a section stay with it', async () => {
    const sect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
    const either = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="w14">${sect}</mc:Choice></mc:AlternateContent>`
    for (const [accept, own] of [true, false].flatMap((x) => [sect, either].map((y) => [x, `<w:rPr><w:i/></w:rPr>${y}`] as const))) {
      let d = await file(p('One', HEAD) + p('Two', MID + own) + p('last'))
      back('1')(d)
      await d.settle()
      expect(await d.xml()).toContain(HEAD + own + '<w:pPrChange')
      d = ready(await d.reopen())
      decide(accept, '0', 3)(d)
      await d.settle()
      expect(await d.xml()).toContain(`<w:pPr>${accept ? HEAD : MID}${own}</w:pPr>`)
    }
  })

  test('a first one that is written with names of its own for the elements', async () => {
    const one = '<q:p xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><q:pPr><q:jc q:val="center"/></q:pPr><q:r><q:t>One</q:t></q:r></q:p>'
    const d = await file(one + p('Two', QUOTE) + p('last'))
    await does(d, back('1'), ['~ One¶del', '~ Two', ' last'])
    expect(await d.xml()).toContain('<w:pPr><q:jc xmlns:q="http')
    expect(await decided(d, true)).toEqual(['~ OneTwo', ' last'])
  })

  test('a format given to it then stays when it is accepted, and goes with the join when it is rejected', async () => {
    const d = await file(p('One', HEAD) + p('Two', QUOTE) + p('last'))
    back('1')(d)
    at(d, sel('1', 1))
    d.ed.setPara({ align: 'center' }, { align: 'center' })
    await d.settle()
    expect((await props(d))[1]).toBe(HEAD + MID + was(QUOTE))
    const again = ready(await d.reopen())
    expect(await decided(again, true)).toEqual(['H~ OneTwo', ' last'])
    expect(await decided(d, false)).toEqual(['H One', 'Q Two', ' last'])
  })

  test('copied and pasted elsewhere it is no change', async () => {
    const d = await file(p('One', HEAD) + p('Two', MID) + p('last'))
    back('1')(d)
    await d.settle()
    const data = new Map<string, string>()
    const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
    d.ed.copy(sel('1', 0, '2', 0), dt, false)
    d.ed.pasteRich(at(d, sel('2', 4)), dt)
    await d.settle()
    expect([...(await d.xml()).matchAll(/<w:pPrChange/g)].length).toBe(1)
    expect((await d.ed.reviewAll(false)).left).toBe(0)
  })

  test('with Track changes off again, what is deleted from its start on has the look it has', async () => {
    const d = await file(p('One', HEAD) + p('Two', MID) + p('three') + p('last'))
    back('1')(d)
    await d.settle()
    d.ed.setTracking(false)
    cut('0', 0, '1', 1)(d)
    await d.settle()
    expect(looks(d)).toEqual(['H wo', ' three', ' last'])
    expect(await d.xml()).not.toContain('pPrChange')
  })
})

test('in a cell, and the text of a cell pasted over that of another', async () => {
  const d = await file(cell(p('One', HEAD) + p('Two', MID)) + p('last'))
  await does(d, back('0.0.0.1'), ['[H One¶del/H Two]', ' last'])
  expect(await decided(ready(await d.reopen()), false)).toEqual(['[H One/~ Two]', ' last'])
  expect(await decided(d, true)).toEqual(['[H OneTwo]', ' last'])
  const e = await file(cell(`${p('One', HEAD)}${p('Two', MID)}</w:tc><w:tc><w:tcPr/>${p('other')}`) + p('last'))
  const html = '<table><tr><td>new</td><td>x</td></tr></table>'
  e.ed.pasteRich(at(e, sel('0.0.0.0', 1)), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await e.settle()
  expect(plain(await decided(e, true))).toEqual(['[H new, x]', ' last'])
})

test('made-up documents: joins and Enters one after the other; Reject all gives the file, in any order of decisions', async () => {
  let s = 0
  const rnd = (n: number) => (s = (s * 1103515245 + 12345) % 2147483648) % n
  const PPR = ['', HEAD, QUOTE, ITEM, MID, HEAD + MID, PAGE, HEAD + PAGE]
  for (let seed = 1; seed <= Number(process.env.SEEDS ?? 40); seed++) {
    s = seed * 7919
    const d = await file(Array.from({ length: 5 }, (_, i) => p(`${i}abc`, PPR[rnd(PPR.length)])).join('') + p('last'))
    const before = looks(d)
    const log = [`seed ${seed}`, ...before]
    const len = (pa: number) => (d.blocks[pa] as { runs: { text: string }[] }).runs.reduce((x, y) => x + y.text.length, 0)
    for (let k = 1 + rnd(4); k > 0; k--) {
      const n = d.blocks.length
      const x = rnd(n - 1)
      const y = Math.min(n - 1, x + 1 + rnd(2))
      const acts: [string, Act][] = [
        [`back ${x + 1}`, back(String(x + 1))],
        [`del ${x}`, del(String(x), len(x))],
        [`cut ${x} ${y}`, cut(String(x), 1, String(y), 1)],
        [`whole ${x} ${y}`, cut(String(x), 0, String(y), 1)],
        [`enter ${x}`, enter(String(x), rnd(len(x) + 1))],
        [`type ${x}`, typed('Q', String(x), Math.min(1, len(x)), String(y), Math.min(2, len(y)))],
      ]
      const [name, act] = acts[rnd(acts.length)]
      log.push(name)
      act(d)
      await d.settle()
    }
    const now = looks(d)
    const where = log.join('; ')
    const again = ready(await d.reopen())
    expect([where, looks(again)]).toEqual([where, now])
    expect([where, await decided(again, false)]).toEqual([where, before])
    // one mark at a time, rejected from any end
    for (let left = 40; left > 0; left--) {
      const marks = d.blocks.flatMap((b, i) => (b.t === 'p' && (b.end || b.runs.some((y) => y.tc)) ? [i] : []))
      if (!marks.length) break
      const i = marks[rnd(marks.length)]
      at(d, sel(String(i), 0, String(Math.min(i + 1, d.blocks.length - 1)), 0))
      if (i === d.blocks.length - 1) at(d, sel(String(i), 0, String(i), len(i)))
      d.ed.review(false)
      await d.settle()
    }
    expect([where, looks(d)]).toEqual([where, before])
    expect([where, (await d.xml()).includes('pPrChange')]).toEqual([where, false])
    while (d.ed.canUndo) d.ed.undo()
    await d.settle()
    expect([where, looks(d)]).toEqual([where, before])
    while (open.length) open.pop()!.close()
  }
}, 60_000)

describe('in a room', () => {
  const body = p('One', HEAD) + p('Two', MID) + p('three', QUOTE) + p('last')
  const room = async () => {
    const it = await docxRoom(body, (blocks) => blocks.map(look), PARTS)
    for (const c of [it.a, it.b]) {
      c.ed.input.sel = () => c.ed.input.lastSel
      c.ed.input.readSel = () => null
      c.ed.setTracking(true)
    }
    return it
  }
  for (const accept of [true, false])
    test(`one joins, the other types in the second one and ${accept ? 'accepts' : 'rejects'}`, async () => {
      const { a, b, shows } = await room()
      const before = (await shows()) as string[]
      back('1')(a)
      expect(await shows()).toEqual(['H One¶del', 'H Two', 'Q three', ' last'])
      typed('!', '1', 3, '1', 3)(b)
      await shows()
      expect((await b.ed.reviewAll(accept)).left).toBe(0)
      expect(await shows()).toEqual(accept ? ['H OneTwo!', 'Q three', ' last'] : before)
      b.ed.undo()
      expect(await shows()).toEqual(['H One¶del', 'H Two{+}!', 'Q three', ' last'])
    })

  test('two join at once: one below the other, and the same two', async () => {
    const { a, b, shows } = await room()
    const before = await shows()
    back('1')(a)
    back('2')(b)
    const now = (await shows()) as string[]
    expect(now.map((x) => x.endsWith('¶del'))).toEqual([true, true, false, false])
    await a.ed.reviewAll(false)
    expect(await shows()).toEqual(before)
    back('1')(a)
    back('1')(b)
    await shows()
    await b.ed.reviewAll(true)
    expect(await shows()).toEqual(['H OneTwo', 'Q three', ' last'])
  })
})
