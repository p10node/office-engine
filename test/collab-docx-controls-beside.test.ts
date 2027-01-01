/**
 * Content controls, links and tags that come to stand side by side stay the ones they are: Enter between two of them and
 * Backspace give back the line, with both; and every copy of a room, one that joins later too, has the same file.
 *
 *   BESIDE_SEEDS=500 bun test test/collab-docx-controls-beside.test.ts   more made-up documents
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { compact } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import type { Snapshot } from '../src/collab/protocol'
import { DocumentClient } from '../src/core/worker/client'
import { opBackspace, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { normalize, plen, type RRun } from '../src/react/edit/rich'
import { bareDocx } from './docx-builder'
import { at, bodyOf, closeAll, load, room, settle, type Copy } from './docx-copies'

afterEach(closeAll)

let id = 0
const t = (text: string, pr = '') => `<w:r>${pr && `<w:rPr>${pr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const control = (tag: string, xml: string, kind = '<w:text/>') => `<w:sdt><w:sdtPr><w:id w:val="${++id}"/><w:tag w:val="${tag}"/>${kind}</w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`
const link = (tip: string, xml: string) => `<w:hyperlink w:anchor="top" w:tooltip="${tip}">${xml}</w:hyperlink>`
const smart = (tag: string, xml: string) => `<w:smartTag w:uri="u" w:element="${tag}">${xml}</w:smartTag>`
const p = (...xml: string[]) => `<w:p>${xml.join('')}</w:p>`
const LIST = '<w:dropDownList><w:listItem w:displayText="Draft" w:value="1"/><w:listItem w:displayText="Final" w:value="2"/></w:dropDownList>'
const DATE = '<w:date><w:dateFormat w:val="yyyy"/></w:date>'

/** the text of a body, `{A:` `}` around what stands in A, a `¶` before each paragraph */
const shown = (xml: string) =>
  xml
    .replace(/<w:sdt><w:sdtPr>[^]*?<w:tag w:val="(\w+)"\/>[^]*?<w:sdtContent>/g, '{$1:')
    .replace(/<w:hyperlink [^>]*w:tooltip="(\w+)"[^>]*>|<w:smartTag [^>]*w:element="(\w+)"[^>]*>/g, (_, a, b) => `{${a ?? b}:`)
    .replace(/<\/w:(?:sdt|hyperlink|smartTag)>/g, '}')
    .replace(/<w:p(?: [^>]*)?>/g, '¶')
    .replace(/<[^>]*>/g, '')
type Doc = { client: DocumentClient; ed: Copy['ed']; st: Copy['st'] }
const body = async (c: { client: DocumentClient }) => bodyOf((await c.client.call('save')) as Blob)
const saved = async (c: { client: DocumentClient }) => shown(await body(c))
const idle = async (c: Doc) => {
  for (let i = 0; i < 4 || c.ed.busy; i++) await new Promise<void>((r) => setImmediate(r))
}
/** the words `[pa, from, to]` copied and put in at `to` */
const copied = async (c: Doc, [pa, from, end]: [string, number, number], to: [string, number]) => {
  const held = new Map<string, string>()
  const data = { files: [], items: [], types: [], setData: (k: string, v: string) => void held.set(k, v), getData: (k: string) => held.get(k) ?? '' } as unknown as DataTransfer
  c.ed.copy((c.ed.input.lastSel = at(pa, from, pa, end)), data, false)
  await idle(c)
  return () => void c.ed.pasteRich((c.ed.input.lastSel = at(...to)), data)
}

describe('Enter between two of them, and joined again', () => {
  test.each<[string, string[], string]>([
    ['controls for plain text', [control('A', t('First')), control('B', t('Last'))], '{A:First}{B:Last}'],
    ['a list and a date', [control('A', t('Draft'), LIST), control('B', t('2027'), DATE)], '{A:Draft}{B:2027}'],
    ['links to one place', [link('A', t('First')), link('B', t('Last'))], '{A:First}{B:Last}'],
    ['tags', [smart('A', t('First')), smart('B', t('Last'))], '{A:First}{B:Last}'],
    ['two inside another one', [control('O', t('Mr ') + control('A', t('First'), '') + control('B', t('Last'), ''), '')], '{O:Mr {A:First}{B:Last}}'],
    ['the end of one in another one, and the next', [control('O', t('Mr ') + control('A', t('First'), ''), ''), control('B', t('Last'), '')], '{O:Mr {A:First}}{B:Last}'],
  ])('%s', async (_, xml, both) => {
    const c = await load(await bareDocx(p(t('Name '), ...xml, t(' z')) + p(t('end'))))
    const [line, rest] = [`¶Name ${both} z`, '¶end']
    const o = line.replace(/\{\w:|\}|¶/g, '').search(/Last|2027/)
    const halves = both.startsWith('{O:Mr {A:First}{') ? '¶Name {O:Mr {A:First}}¶{O:{B:Last}} z' : `¶Name ${both.replace('{B:', '¶{B:')} z`
    for (const joined of [() => opBackspace(c.ed, at('1', 0)), () => opDeleteForward(c.ed, at('0', o))]) {
      opEnter(c.ed, at('0', o))
      await idle(c)
      expect(await saved(c)).toBe(halves + rest)
      joined()
      await idle(c)
      expect(await saved(c)).toBe(line + rest)
      // (and back and forth once more)
      for (const [step, want] of [['undo', halves], ['undo', line], ['redo', halves], ['redo', line]] as const) {
        c.ed[step]()
        await idle(c)
        expect(await saved(c)).toBe(want + rest)
      }
    }
  })

  test('the two lines of a file that end and begin with one', async () => {
    const c = await load(await bareDocx(p(t('Name '), control('A', t('First'))) + p(control('B', t('Last')), t(' z'))))
    for (const pa of ['0', '1']) opInsert(c.ed, at(pa, plen((c.st.blocks[Number(pa)] as { runs: RRun[] }).runs)), '!')
    await idle(c)
    opBackspace(c.ed, at('1', 0))
    await idle(c)
    expect(await saved(c)).toBe('¶Name {A:First!}{B:Last} z!')
  })

  test('one control that Enter split is one again, and a file saved many times gets no more runs', async () => {
    // (the second of its line, of three pieces that look alike)
    const alike = (tag: string, ...texts: string[]) => control(tag, texts.map((x, i) => `<w:r w:rsidR="00A1B2C${i}"><w:t>${x}</w:t></w:r>`).join(''))
    let file = await bareDocx(p(t('To '), control('X', t('you')), t(' '), alike('A', 'Fi', 'rst', 'One'), t(' z')))
    for (let i = 1; i <= 3; i++) {
      const c = await load(file)
      for (const o of [9, 12, 8]) {
        opEnter(c.ed, at('0', o))
        await idle(c)
        opInsert(c.ed, at('1', 0), '+')
        await idle(c)
        opBackspace(c.ed, at('1', 0))
        await idle(c)
      }
      const xml = await body(c)
      expect(shown(xml).replaceAll('+', '')).toBe('¶To {X:you} {A:FirstOne} z')
      expect(shown(xml).split('+').length).toBe(3 * i + 1)
      expect(xml.match(/<w:r[ >]/g)!.length).toBe(5)
      file = (await c.client.call('save')) as Blob
    }
  })
})

describe('in a room', () => {
  const FILE = () => bareDocx(p(t('Name '), control('A', t('First one')), t(' and '), control('B', t('Last')), t(' z')) + p(t('end')))
  /** somebody who joins now: from the log, and from the snapshot a server makes of it */
  const late = async (r: Awaited<ReturnType<typeof room>>, src: Blob) => {
    const all = [await r.late()]
    const server = await DocumentClient.open(src, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: r.hub.rooms.get('d')!.log })))
    all.push({ client: server } as Copy)
    expect(r.hub.snapshot('d', snap)).toBe(true)
    return all
  }

  test('a word of one control put in before the next one is no part of that one, for who joins later too', async () => {
    const src = await FILE()
    const r = await room(src)
    const [a, b] = r.copies
    opEnter(a.ed, at('0', 19))
    await settle(a, b)
    const put = await copied(a, ['0', 5, 10], ['1', 0])
    put()
    await settle(a, b)
    const [c, server] = await late(r, src)
    await settle(a, b, c)
    for (const x of [a, b, c, server]) expect(await saved(x)).toBe('¶Name {A:First one} and ¶{A:First}{B:Last} z¶end')
    // (and it goes on)
    opBackspace(c.ed, at('1', 0))
    opInsert(b.ed, at('2', 3), '!')
    await settle(a, b, c)
    for (const x of [a, b, c]) expect(await saved(x)).toBe('¶Name {A:First one} and {A:First}{B:Last} z¶end!')
  })

  test('joined by one while the other types in one of them', async () => {
    for (const order of [[0, 1], [1, 0]]) {
      const src = await bareDocx(p(t('Name '), control('A', t('First')), control('B', t('Last')), t(' z')))
      const r = await room(src)
      const [a, b] = r.copies
      opEnter(a.ed, at('0', 10))
      await settle(a, b)
      const acts: [Copy, () => void][] = [[a, () => opBackspace(a.ed, at('1', 0))], [b, () => opInsert(b.ed, at('1', 2), 'u')]]
      await r.atOnce(...order.map((i) => acts[i]))
      const files = [await saved(a), await saved(b), await saved(await r.late().then(async (c) => (await settle(a, b, c), c)))]
      expect(new Set(files).size).toBe(1)
      expect(files[0]).toMatch(/^¶Name \{A:First\}(¶)?\{B:Lau?st\} z$/)
      closeAll()
    }
  })
})

test('made-up lines of them: every letter stays in those it was in, in every copy, and Undo gives the file back', async () => {
  const many = Number(process.env.BESIDE_SEEDS) || 24
  for (let seed = 1; seed <= many; seed++) {
    let s = seed * 7919 + 3
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    let [code, tags] = [0x100, 0]
    const word = () => t(Array.from({ length: 1 + rnd(3) }, () => String.fromCharCode(code++)).join(''), rnd(4) ? '' : '<w:b/>')
    const one = (deep: boolean): string => {
      const tag = `T${tags++}`
      const xml = deep && !rnd(3) ? (rnd(2) ? word() : '') + one(false) + one(false) : word() + (rnd(2) ? word() : '')
      return rnd(3) ? control(tag, xml, '') : rnd(2) || xml.includes('hyperlink') ? smart(tag, xml) : link(tag, xml)
    }
    const text = Array.from({ length: 3 }, () => p(...Array.from({ length: 2 + rnd(3) }, () => (rnd(4) ? one(true) : word())))).join('')
    /** each letter of the file, and what it stands in */
    const places = (xml: string) => {
      const out = new Map<string, string>()
      const open: string[] = []
      for (const m of shown(xml).matchAll(/\{(\w+):|\}|[\u0100-\uffff]/g)) {
        if (m[1]) open.push(m[1])
        else if (m[0] === '}') open.pop()
        else out.set(m[0], [...open].sort().join())
      }
      return out
    }
    const was = places(text)
    const log: string[] = []
    /** Enter at an edge of a run; the line joined to the one before, the last one split off mostly; a letter; Undo and Redo */
    const act = (c: Doc, who = '', made: { line?: number }) => {
      const k = rnd(c.st.blocks.length)
      const runs = (c.st.blocks[k] as { runs: RRun[] }).runs
      const edge = plen(runs.slice(0, rnd(runs.length + 1)))
      const kind = rnd(9)
      const back = Math.min(rnd(4) && made.line !== undefined ? made.line : k, c.st.blocks.length - 1)
      log.push(`${who}${kind}@${kind > 2 && kind < 6 ? back : `${k}.${edge}`}`)
      if (kind < 3) (opEnter(c.ed, at(String(k), edge)), (made.line = k + 1))
      else if (kind < 6) opBackspace(c.ed, at(String(back), 0))
      else if (kind < 7) opInsert(c.ed, at(String(k), edge), 'q')
      else c.ed[kind < 8 ? 'undo' : 'redo']()
    }
    const check = (xml: string) => {
      const gone = [...places(xml)].filter(([c, x]) => was.get(c) !== x)
      if (gone.length) throw new Error(`seed ${seed}: ${log.join(' ')}\n${shown(text)}\n${shown(xml)}\n${gone.join(' ')}`)
    }
    const src = await bareDocx(text)
    for (let n = 0; n < 4; n++) {
      const c = await load(src)
      const [before, made] = [await body(c), {}]
      log.length = 0
      for (let i = 0; i < 8; i++) (act(c, '', made), await idle(c))
      check(await body(c))
      for (let i = 0; i < 9; i++) (c.ed.undo(), await idle(c))
      expect(await body(c)).toBe(before)
      closeAll()
    }
    if (seed % 3) continue
    const r = await room(src)
    const made = [{}, {}]
    log.length = 0
    for (let i = 0; i < 5; i++) {
      const [x, y] = rnd(2) ? [0, 1] : [1, 0]
      await r.atOnce([r.copies[x], () => act(r.copies[x], 'ab'[x], made[x])], [r.copies[y], () => void (rnd(2) && act(r.copies[y], 'ab'[y], made[y]))])
    }
    const all = [...r.copies, await r.late()]
    await settle(...all)
    const files = await Promise.all(all.map(body))
    if (new Set(files).size > 1) throw new Error(`seed ${seed}: ${log.join(' ')}\n${files.map(shown).join('\n')}`)
    check(files[0])
    closeAll()
  }
}, 1_800_000)

test('runs in a control or a link are one only when they come from one run of the file', () => {
  const run = (text: string, src: number[], rp?: string) => ({ t: 'text', text, src, ...(rp ? { rp } : {}) }) as RRun
  const cut = (...runs: RRun[]) => normalize(runs).map((r) => r.text)
  expect(cut(run('a', [1, 1], 'x|w1'), run('b', [1, 2], 'x|w1'))).toEqual(['a', 'b'])
  expect(cut(run('a', [1, 1], '|w1'), run('b', [2, 1], '|w1'))).toEqual(['a', 'b'])
  expect(cut(run('a', [1, 1], '|w1'), run('b', [1, 1], '|w1'))).toEqual(['ab'])
  expect(cut(run('a', [1, 1], 'x'), run('b', [1, 2], 'x'))).toEqual(['ab'])
  expect(cut(run('a', [1, 1]), run('b', [2, 1]))).toEqual(['ab'])
})
