/** A link of its own (w:hyperlink) among the words of a link that the file writes as a HYPERLINK field: both are kept */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { getAttr, isNode, kidOf, local, parseRaw, type RChild } from '../src/core/raw'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import type { DocxEditor } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { runsText, type RRun } from '../src/react/edit/rich'
import { bareDocx } from './docx-builder'
import { clients, field, fld, instr, openBlob, p, run } from './docx-holds'
import { docxRoom } from './docx-room'
import { problems } from './docx-valid'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const INNER = 'https://inner.example/i'
const OUTER = 'https://outer.example/o'
const NEW = 'https://new.example/n'
const PARTS = { rels: `<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${INNER}" TargetMode="External"/>` }
const inner = (inside: string, to = 'r:id="rIdL"') => `<w:hyperlink ${to} w:tooltip="Read this">${inside}</w:hyperlink>`
const outer = (inside: string) => field(`HYPERLINK "${OUTER}"`, inside)
const symbol = '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>'
const SEE = p(run('See '), outer(run('ho') + inner(run('XY')) + run('use')), run(' now'))
const WAS = 'See {o:ho<i:XY>use} now'

/**
 * What the body of a saved file says, one that Word opens: `{o:…}` a field and `<i:…>` a w:hyperlink, each with the last
 * letter of its address, `*…*` bold, `#` a symbol, `|` between paragraphs
 */
async function reads(blob: Blob) {
  const zip = await ZipArchive.open(new BlobSource(blob))
  const [xml, rels] = [await zip.text('word/document.xml'), await zip.text('word/_rels/document.xml.rels')]
  expect(problems(xml)).toEqual([])
  const say = (n: RChild): string => {
    if (!isNode(n)) return n
    const inside = () => n.c.map(say).join('')
    switch (local(n.q)) {
      case 'hyperlink':
        return `<${(getAttr(n, 'w:anchor') ?? new RegExp(`<[^>]* Id="${getAttr(n, 'r:id')}"[^>]*`).exec(rels)![0].match(/ Target="([^"]*)/)![1]).at(-1)}:${inside()}>`
      case 'fldChar':
        return { begin: '{', separate: ':', end: '}' }[getAttr(n, 'w:fldCharType')!]!
      case 'instrText':
        return /\w(?=\W*$)/.exec(inside())![0]
      case 'sym':
        return '#'
      case 'r':
        return kidOf(kidOf(n, 'rPr'), 'b') ? `*${inside()}*` : inside()
      case 'p':
        return inside() + '|'
      default:
        return inside()
    }
  }
  return say(parseRaw(/<w:body>[^]*<\/w:body>/.exec(xml)![0])[0]).replaceAll('**', '').slice(0, -1)
}

type Host = { ed: DocxEditor; st: { blocks: Block[] } }
const text = (d: Host, pa = '0') => runsText((d.st.blocks[+pa] as Paragraph).runs as RRun[])
/** selects from `before` (a caret: nothing else) to the end of `words` in the first paragraph that has them */
const select = (d: Host, before: string, words = '') => {
  const pa = String(d.st.blocks.findIndex((_, i) => text(d, String(i)).includes(before + words)))
  const o = text(d, pa).indexOf(before + words) + before.length
  const sel = { a: { pa, o }, f: { pa, o: o + words.length } }
  d.ed.input.sel = () => d.ed.input.lastSel
  return (d.ed.input.lastSel = sel)
}

/** what is done in the paragraph, and what the file says then */
const DOES: Record<string, [(d: Host) => unknown, string]> = {
  'a letter typed before the links': [(d) => opInsert(d.ed, select(d, 'S'), 'z'), 'Szee {o:ho<i:XY>use} now'],
  'a letter typed in the outer one': [(d) => opInsert(d.ed, select(d, 'us'), 'z'), 'See {o:ho<i:XY>usze} now'],
  'a letter typed in the inner one': [(d) => opInsert(d.ed, select(d, 'X'), 'z'), 'See {o:ho<i:XzY>use} now'],
  'a letter of the inner one deleted': [(d) => opDelete(d.ed, select(d, 'ho', 'X')), 'See {o:ho<i:Y>use} now'],
  'the words before the inner one typed over': [(d) => opInsert(d.ed, select(d, '', 'ho'), 'z'), 'See {o:z<i:XY>use} now'],
  'some of it made bold': [(d) => (select(d, 'X', 'Yu'), d.ed.toggle('b')), 'See {o:ho<i:X*Y*>*u*se} now'],
  'the paragraph centred': [(d) => (select(d, 'S'), d.ed.setPara({ align: 'center' })), WAS],
  'Enter before the links': [(d) => opEnter(d.ed, select(d, 'Se')), 'Se|e {o:ho<i:XY>use} now'],
}

describe('a link within the words of a link that is a field', () => {
  const edit = async (body: string) => {
    const d = await openBlob(await bareDocx(body, PARTS))
    return { ...d, file: async () => (await d.settle(), reads((await d.client.call('save')) as Blob)) }
  }
  /** the links that are shown: `o ho` for words with the address …/o */
  const links = (d: Host, pa = '0') => (d.st.blocks[+pa] as Paragraph).runs.flatMap((r) => (r.t === 'text' && r.href ? [`${r.href.at(-1)} ${r.text}`] : []))

  test('has its own address; a file opened and saved keeps its bytes', async () => {
    const src = await bareDocx(SEE, PARTS)
    const d = await openBlob(src)
    expect(links(d)).toEqual(['o ho', 'i XY', 'o use'])
    const [was, now] = await Promise.all([src, (await d.client.call('save')) as Blob].map(async (b) => (await ZipArchive.open(new BlobSource(b))).text('word/document.xml')))
    expect(now).toBe(was)
  })

  for (const [what, [act, want]] of Object.entries(DOES))
    test(`is there after ${what}, undone and done again`, async () => {
      const d = await edit(SEE)
      expect(await d.file()).toBe(WAS)
      act(d)
      expect(await d.file()).toBe(want)
      d.ed.undo()
      expect(await d.file()).toBe(WAS)
      d.ed.redo()
      expect(await d.file()).toBe(want)
    })

  test('is the whole result, leads to a place in the document, has a field or a symbol in it', async () => {
    for (const [result, shown, want] of [
      [inner(run('XY')), ['i XY'], '{o:<i:XY>}'],
      [run('ho') + inner(run('XY'), 'w:anchor="top"'), ['o ho', 'p XY'], '{o:ho<p:XY>}'],
      [inner(run('XY') + symbol) + run('use'), ['i XY', 'o use'], '{o:<i:XY#>use}'],
      [run('ho') + inner(run('X') + field('PAGEREF _Toc7', run('12')) + run('Y')), ['o ho', 'i X', 'i 12', 'i Y'], '{o:ho<i:X{7:12}Y>}'],
    ] as const) {
      const d = await edit(p(run('See '), outer(result)))
      expect(links(d)).toEqual([...shown])
      await d.type('z', 1)
      expect(await d.file()).toBe(`Szee ${want}`)
    }
  })

  test('has its own address in a field over two paragraphs too', async () => {
    const d = await edit(p(run('See '), fld('begin'), instr(`HYPERLINK "${OUTER}"`), fld('separate'), run('ho')) + p(run('use '), inner(run('XY')), run(' up'), fld('end'), run(' now')))
    expect([links(d, '0'), links(d, '1')]).toEqual([['o ho'], ['o use ', 'i XY', 'o  up']])
  })

  test('another address given in it is for it alone, one given beside it for all of the link; Remove link takes off both', async () => {
    for (const [at, url, want] of [
      ['X', NEW, 'See {o:ho<n:XY>use} now'],
      ['us', NEW, 'See <n:hoXYuse> now'],
      ['X', null, 'See hoXYuse now'],
      ['us', null, 'See hoXYuse now'],
    ] as const) {
      const d = await edit(SEE)
      await d.ed.setLink(url, select(d, at))
      expect(await d.file()).toBe(want)
      d.ed.undo()
      expect(await d.file()).toBe(WAS)
    }
  })

  test('the field goes whole with both links, or for another address, where its last mark is in the element of the inner one', async () => {
    const begin = fld('begin') + instr(`HYPERLINK "${OUTER}"`) + fld('separate')
    for (const [result, url, want] of [
      [run('ho') + inner(run('XY') + fld('end')), null, 'hoXY'],
      [run('ho') + inner(run('X') + fld('end') + run('Y')), null, 'hoXY'],
      [inner(run('XY') + fld('end')), NEW, '<n:XY>'],
    ] as const) {
      const d = await edit(p(run('See '), begin, result, run(' now')))
      const was = await d.file()
      await d.ed.setLink(url, select(d, 'X'))
      expect(await d.file()).toBe(`See ${want} now`)
      d.ed.undo()
      expect(await d.file()).toBe(was)
    }
  })

  test('another address is for it alone too when its words are selected with a mark of the field beside them; for two such links both', async () => {
    for (const [result, before, words, after, want] of [
      [run('ho') + inner(run('XY')), 0, 'XY', 1, '{o:ho<n:XY>}'],
      [inner(run('XY')) + run('use'), 3, 'XY', 0, '{o:<n:XY>use}'],
      [run('ho') + inner(run('X')) + inner(run('Y'), 'w:anchor="top"') + run('use'), 0, 'XY', 0, '{o:ho<n:XY>use}'],
    ] as const) {
      const d = await edit(p(run('See '), outer(result), run(' now')))
      const was = await d.file()
      const { a, f } = select(d, '', words)
      await d.ed.setLink(NEW, { a: { ...a, o: a.o - before }, f: { ...f, o: f.o + after } })
      expect(await d.file()).toBe(`See ${want} now`)
      d.ed.undo()
      expect(await d.file()).toBe(was)
    }
  })

  test('what is typed beside it or over all of it is in the outer one, and looks like that', async () => {
    const look = (t: string) => run(t, '<w:rStyle w:val="Hyperlink"/>')
    for (const [before, words, want] of [
      ['ho', '', '{o:hoz<i:XY>use}'],
      ['XY', '', '{o:ho<i:XY>zuse}'],
      ['ho', 'XY', '{o:hozuse}'],
    ] as const) {
      const d = await edit(p(run('See '), outer(look('ho') + inner(look('XY')) + look('use')), run(' now')))
      opInsert(d.ed, select(d, before, words), 'z')
      expect(await d.file()).toBe(`See ${want} now`)
      const xml = await (await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob))).text('word/document.xml')
      expect(xml).toMatch(/<w:rStyle w:val="Hyperlink"\/><\/w:rPr><w:t[^>]*>[^<]*z/)
    }
  })
})

describe('in a room', () => {
  const open = (body: string) => docxRoom(body, (blocks) => blocks.map((b) => (b as Paragraph).runs.map((r) => (r.t === 'text' ? [r.text, r.href, !!r.s?.b] : r.t))), PARTS)
  type Room = Awaited<ReturnType<typeof open>>
  /** each does their part before they hear of the other's, that of `first` comes first; what the file of both says */
  const atOnce = async ({ a, b, shows }: Room, first: number, ...acts: ((d: Host) => unknown)[]) => {
    const both = [a, b]
    for (const c of both) c.line.drop()
    acts.forEach((act, i) => act(both[i]))
    both[first].line.connect()
    for (let i = 0; i < 2000 && (both[first].collab.pending || both[first].collab.status !== 'live'); i++) await new Promise<void>((r) => setImmediate(r))
    both[1 - first].line.connect()
    await shows()
    expect(await b.xml()).toBe(await a.xml())
    return reads(await a.save())
  }

  test('such a link is there for both after what two do at the same moment, whoever is first', async () => {
    const d = Object.fromEntries(Object.entries(DOES).map(([what, [act]]) => [what, act]))
    for (const [ann, bob, want] of [
      [d['a letter typed before the links'], d['the paragraph centred'], 'Szee {o:ho<i:XY>use} now'],
      [d['a letter typed in the inner one'], d['some of it made bold'], 'See {o:ho<i:Xz*Y*>*u*se} now'],
      [d['a letter typed in the outer one'], d['a letter of the inner one deleted'], 'See {o:ho<i:Y>usze} now'],
    ] as const)
      for (const first of [0, 1]) expect(await atOnce(await open(SEE), first, ann, bob)).toBe(want)
  })

  test('a linked word pasted among the words of a link is the same for both, whatever is typed next', async () => {
    for (const first of [0, 1]) {
      const room = await open(p(run('See '), outer(run('house')), run(' now')))
      const lk = await room.a.client.call('docx.link', INNER)
      const paste = (d: Host) => opInsertRuns(d.ed, select(d, 'ho'), [[{ t: 'text', text: 'XY', href: INNER, lk, s: {}, d: {} } as RRun]], { want: true } as never)
      expect(await atOnce(room, first, paste, (d) => opInsert(d.ed, select(d, 'S'), 'z'))).toBe('Szee {o:ho<i:XY>use} now')
      opInsert(room.a.ed, select(room.a, 'S'), 'y')
      await room.shows()
      expect([await reads(await room.a.save()), await reads(await room.b.save())]).toEqual(Array(2).fill('Syzee {o:ho<i:XY>use} now'))
    }
  })
})
