/** Numbered lists that are pasted: each begins at its own number, with its own kind of number (#1314) */
import { afterEach, describe, expect, test } from 'bun:test'
import { CollabHub, compact, MemoryTransport, startCollab } from '../src/collab'
import { docxHost } from '../src/collab/docx-host'
import { markerNumber } from '../src/core/docx/list-starts'
import { formatNumber, readNumber } from '../src/core/docx/numbering'
import type { Block } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import type { DocState } from '../src/react/docx/DocxEditor'
import { saveHtml } from '../src/core/htmlcheck'
import { saveMarkdown } from '../src/core/markdown/save'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { docxBodyHtml } from '../src/react/file/text'
import { bareDocx, item, listParts, para, table, wordPart } from './docx-builder'
import { docxRoom } from './docx-room'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, textOf, zipOf } from './odt-check'

afterEach(closeAll)

type Editor = Doc['ed']
const caret = (pa: string, o = 0) => ({ a: { pa, o }, f: { pa, o } })
const put = (ed: Editor, html: string, pa: string, o = 0) =>
  ed.pasteRich((ed.input.lastSel = caret(pa, o)), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
const paste = async (d: Doc, html: string, pa: string, o = 0) => {
  put(d.ed, html, pa, o)
  await Bun.sleep(2)
  await d.settle()
}
/** the marker and the text of each paragraph, those of a table's cells in [ ] */
const shown = (blocks: Block[]): string => blocks.map((b) => (b.t === 'p' ? `${b.marker?.text ?? ''}${textOf(b)}` : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => shown(c.blocks)).join('|')).join('|')}]` : b.t)).join(' ')
const numbering = async (blob: Blob) => {
  const zip = await zipOf(blob)
  return zip.has('word/numbering.xml') ? await zip.text('word/numbering.xml') : ''
}
const ids = (xml: string, tag: string, attr: string) => [...xml.matchAll(new RegExp(`<w:${tag} [^>]*w:${attr}="(\\d+)"`, 'g'))].map((m) => m[1])
/** what is shown, after a look at the saved file: it is valid, and shows the same */
const both = async (d: Doc) => {
  const blob = (await d.client.call('save')) as Blob
  expect(problems(await (await zipOf(blob)).text('word/document.xml'))).toEqual([])
  const xml = await numbering(blob)
  // (every id once, the definitions before the lists, a start before a level)
  for (const [tag, attr] of [['abstractNum', 'abstractNumId'], ['num', 'numId']]) expect(new Set(ids(xml, tag, attr)).size).toBe(ids(xml, tag, attr).length)
  expect(xml).not.toMatch(/<w:num [^]*<w:abstractNum |<\/w:lvl><w:startOverride/)
  expect(shown((await open(blob, {}, 'again.docx')).st.blocks)).toBe(shown(d.st.blocks))
  return shown(d.st.blocks)
}
const EMPTY = para('Top') + para('') + para('End')
const ol = (items: string, attrs = '') => `<ol${attrs}>${[...items].map((x) => `<li>${x}</li>`).join('')}</ol>`
const word = (lfo: number, level: number, marker: string, text: string) =>
  `<p class=MsoListParagraph style='mso-list:l0 level${level} lfo${lfo}'><![if !supportLists]><span style='mso-list:Ignore'>${marker}<span>&nbsp;&nbsp;</span></span><![endif]>${text}</p>`
const google = (type: string, ...items: string[]) => items.map((t) => `<li dir="ltr" style="list-style-type:${type}" aria-level="1"><p dir="ltr"><span>${t}</span></p></li>`).join('')
const TWO = `${ol('ab')}<p>t</p>${ol('cd')}`

describe('pasted into an empty line', () => {
  for (const [name, html, want] of [
    ['three lists of a page, one of them from 8', `<p>Morning</p>${ol('ab')}<p>Evening</p>${ol('cd')}<p>On</p>${ol('ef', ' start="8"')}`, 'Morning 1.a 2.b Evening 1.c 2.d On 8.e 9.f'],
    ['one list from 8', ol('ab', ' start=8'), '8.a 9.b'],
    ['one list from 0', ol('ab', ' start=0'), '0.a 1.b'],
    ['two with nothing between them', ol('ab') + ol('cd'), '1.a 2.b 1.c 2.d'],
    ['an item with a number of its own', '<ol><li>a</li><li value="4">b</li><li>c</li></ol>', '1.a 4.b 5.c'],
    ['a number of its own that is none', '<ol><li>a</li><li value="x">b</li><li value="-3">c</li><li value="">d</li></ol>', '1.a 2.b 3.c 4.d'],
    ['letters and Roman numbers', ol('ab', ' type="a"') + '<p>t</p>' + ol('cd', ' type="I"') + ol('ef', ' type="A" start="3"') + ol('gh', ' type="i"'), 'a.a b.b t I.c II.d C.e D.f i.g ii.h'],
    ['a kind said by CSS, of the list or of its items', `<ol style="list-style: upper-roman inside"><li>a</li></ol>${google('lower-alpha', 'b', 'c').replace(/^/, '<ol>')}</ol>`, 'I.a a.b b.c'],
    ['a kind said by the page’s style sheet', `<style>ol.x { list-style-type: upper-alpha }</style>${ol('ab', ' class="x"')}`, 'A.a B.b'],
    ['a list that has a kind of number no list here can have', ol('ab', ' style="list-style-type:none"') + '<p>t</p>' + ol('c', ' style="list-style-type:georgian"'), '1.a 2.b t 1.c'],
    ['lists in two lists', `<ol><li>a${ol('xy')}</li><li>b</li></ol><p>t</p><ol><li>c${ol('zw')}</li><li>d${ol('v')}</li></ol>`, '1.a a.x b.y 2.b t 1.c a.z b.w 2.d a.v'],
    ['two lists in one item', `<ol><li>a${ol('xy')}${ol('zw')}</li><li>b</li></ol>`, '1.a a.x b.y a.z b.w 2.b'],
    ['kinds of number at each level', `<ol type=I><li>a<ol type=1><li>x${ol('mn', ' type=A')}</li><li>y</li></ol></li><li>b<ol type=1><li>z</li></ol></li></ol>`, 'I.a 1.x A.m B.n 2.y II.b 1.z'],
    ['numbers in bullets', `<ul><li>a${ol('xy')}</li><li>b${ol('zw')}</li></ul>`, '•a a.x b.y •b a.z b.w'],
    ['bullets in numbers', '<ol><li>a<ul><li>x</li></ul></li><li>b</li></ol><ol><li>c<ul><li>y</li></ul></li><li>d</li></ol>', '1.a ◦x 2.b 1.c ◦y 2.d'],
    ['Google Docs: one that goes on, and another', `<b style="font-weight:normal"><ol>${google('decimal', 'a', 'b')}</ol><p>t</p><ol start="3">${google('decimal', 'c')}</ol><p>u</p><ol>${google('decimal', 'd')}</ol></b>`, '1.a 2.b t 3.c u 1.d'],
    ['LibreOffice', '<ol>\n\t<li><p>a</p></li>\n\t<li><p>b</p></li>\n</ol>\n<ol type="a">\n\t<li><p>c</p></li>\n</ol>\n<ol start="5">\n\t<li><p>d</p></li>\n</ol>', '1.a 2.b a.c 5.d'],
    ['Word on the web: each item in a list of its own', `${ol('a', ' start="1"')}${ol('b', ' start="2"')}<p>t</p>${ol('c', ' start="1"')}${ol('d', ' start="2"')}`, '1.a 2.b t 1.c 2.d'],
    ['Word: two lists, and one that goes on', word(1, 1, '1.', 'a') + word(1, 1, '2.', 'b') + '<p>t</p>' + word(2, 1, '1.', 'c') + word(2, 1, '2.', 'd') + '<p>u</p>' + word(2, 1, '3.', 'e'), '1.a 2.b t 1.c 2.d u 3.e'],
    ['Word: letters, Roman numbers, a start', word(1, 1, 'I.', 'a') + word(1, 1, 'II.', 'b') + word(2, 1, 'h)', 'c') + word(2, 1, 'i)', 'd') + word(3, 1, '8.', 'e'), 'I.a II.b h.c i.d 8.e'],
    ['Word: levels', word(1, 1, '1.', 'a') + word(1, 2, 'a.', 'x') + word(1, 3, 'i.', 'm') + word(1, 3, 'ii.', 'n') + word(1, 1, '2.', 'b') + word(1, 2, 'a.', 'y') + word(2, 1, '1.', 'c'), '1.a a.x i.m ii.n 2.b a.y 1.c'],
    ['Word: numbers no document can have are the next ones of their list', word(1, 1, '1.', 'a') + word(1, 1, '1a.', 'b') + word(1, 1, '1b.', 'c') + word(1, 1, '2.', 'd') + word(1, 1, '3.', 'e'), '1.a 2.b 3.c 2.d 3.e'],
    ['Word: two lists of such numbers', word(1, 1, 'A1.', 'a') + word(1, 1, 'A2.', 'b') + '<p>t</p>' + word(2, 1, 'A1.', 'c') + word(2, 1, 'A2.', 'd'), '1.a 2.b t 1.c 2.d'],
    ['Word: such a number after letters, and first on a level', word(1, 1, 'c.', 'a') + word(1, 1, 'd1.', 'b') + word(1, 1, 'e.', 'c') + word(1, 2, 'x1.', 'x') + word(1, 2, 'x2.', 'y'), 'c.a d.b e.c a.x b.y'],
    ['Word: legal numbers and numbers in other signs are bullets, as before', word(1, 1, '1.1.', 'a') + word(1, 1, '1-', 'b') + word(1, 1, '[1]', 'c'), '•a •b •c'],
    ['a table with lists in an item, and the list goes on', `<ol><li>a</li><li>b<table><tr><td>${ol('xy')}</td><td>${ol('z', ' type=a')}</td></tr></table></li><li>c</li></ol>`, '1.a 2.b [1.x 2.y|a.z] 3.c'],
  ] as const)
    test(name, async () => {
      const d = await open(await bareDocx(EMPTY), {}, 'x.docx')
      await paste(d, html, '1')
      expect(await both(d)).toBe(`Top ${want} End`)
      // (text before a table, the table and the text after it are a step each)
      await d.undoAll()
      expect([shown(d.st.blocks), await numbering(await d.client.call('save'))]).toEqual(['Top  End', ''])
      while (d.ed.canRedo) {
        d.ed.redo()
        await d.settle()
      }
      expect(await both(d)).toBe(`Top ${want} End`)
    })
})

const NUMBERS = listParts('<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>', '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:isLgl/><w:lvlText w:val="%1.%2"/>')
const XYZ = item('X') + item('Y') + item('Z')

describe('beside a list of the document, whose numbers stay', () => {
  for (const [name, body, html, pa, o, want] of [
    ['one list goes on after it, as before', XYZ + para(''), ol('ab'), '3', 0, '1.X 2.Y 3.Z 4.a 5.b'],
    ['two lists', XYZ + para(''), TWO, '3', 0, '1.X 2.Y 3.Z 1.a 2.b t 1.c 2.d'],
    ['in an empty line between two items', item('X') + para('') + item('Z'), TWO, '1', 0, '1.X 1.a 2.b t 1.c 2.d 2.Z'],
    ['at the end of an item: the first list is the one it is in', XYZ, TWO, '1', 1, '1.X 2.Ya 3.b t 1.c 2.d 4.Z'],
    ['in an empty item, a list from 8: it is an item of the one it is in', item('X') + item('') + item('Z'), ol('ab', ' start=8'), '1', 0, '1.X 2.a 3.b 4.Z'],
    ['letters at the end of an item: they are items of the list it is in, the next list has its own', XYZ, ol('ab', ' type=a') + ol('c', ' type=a'), '1', 1, '1.X 2.Ya 3.b a.c 4.Z'],
    ['in an item, text first', XYZ, `<p>t</p>${ol('ab')}<p>u</p>${ol('c')}`, '1', 1, '1.X 2.Yt 1.a 2.b u 1.c 3.Z'],
    ['one item from 5', XYZ + para(''), ol('a', ' start=5'), '3', 0, '1.X 2.Y 3.Z 5.a'],
    ['Roman numbers, in a document whose second level is 1.1', XYZ + para(''), `<ol type=I><li>a${ol('x')}</li></ol><ol type=I><li>b${ol('y', ' type=A')}</li></ol>`, '3', 0, '1.X 2.Y 3.Z I.a 1.1x I.b I.Ay'],
  ] as const)
    test(name, async () => {
      const d = await open(await bareDocx(body + para('End'), NUMBERS), {}, 'x.docx')
      await paste(d, html, pa, o)
      const now = await both(d)
      expect(now.replace(/ +(?=End$)/, ' ')).toBe(`${want} End`)
    })
})

test('pasted again and again, and undone: the file has the lists it shows, and no more', async () => {
  const d = await open(await bareDocx(EMPTY), {}, 'x.docx')
  for (let i = 0; i < 5; i++) {
    await paste(d, TWO, '1')
    d.ed.undo()
    await d.settle()
  }
  await paste(d, TWO + '<p></p><p>.</p>', '1')
  await paste(d, TWO, '6')
  expect(await both(d)).toBe('Top 1.a 2.b t 1.c 2.d 1.a 2.b t 1.c 2.d . End')
  const xml = await numbering(await d.client.call('save'))
  expect([ids(xml, 'num', 'numId').length, ids(xml, 'abstractNum', 'abstractNumId').length]).toEqual([4, 2])
  // (a file saved and opened again goes on from there)
  const again = await open(await d.client.call('save'), {}, 'y.docx')
  await paste(again, TWO, '11')
  expect(await both(again)).toBe('Top 1.a 2.b t 1.c 2.d 1.a 2.b t 1.c 2.d 1.a 2.b t 1.c 2.d. End')
})

test('a list in an item is a level of the list of that item, each kind of number in one list of the file', async () => {
  const d = await open(await bareDocx(EMPTY), {}, 'x.docx')
  await paste(d, '<ol type="I"><li>a<ol type="A"><li>b</li><li>c</li></ol></li><li>d<ol type="A"><li>e</li></ol></li></ol><p>t</p><ol><li>f</li></ol>', '1')
  expect(await both(d)).toBe('Top I.a A.b B.c II.d A.e t 1.f End')
  expect(ids(await numbering(await d.client.call('save')), 'num', 'numId').length).toBe(2)
})

test('gone on with: Enter, "Restart at 1", another level, a list switched on below', async () => {
  const d = await open(await bareDocx(EMPTY), {}, 'x.docx')
  await paste(d, ol('abc', ' type=I start=4') + ol('de'), '1')
  opEnter(d.ed, caret('3', 1))
  opInsert(d.ed, caret('4'), 'new')
  await d.settle()
  expect(await both(d)).toBe('Top IV.a V.b VI.c VII.new 1.d 2.e End')
  // (it keeps its kind of number)
  d.ed.input.lastSel = caret('2')
  d.ed.restartList()
  await d.settle()
  expect(await both(d)).toBe('Top IV.a I.b II.c III.new 1.d 2.e End')
  d.ed.indent(1, caret('3'))
  d.ed.input.lastSel = caret('7')
  d.ed.toggleList('number')
  await d.settle()
  expect(await both(d)).toBe('Top IV.a I.b a.c II.new 1.d 2.e 1.End')
})

test('in a table cell, with tracked changes on, and over text', async () => {
  const d = await open(await bareDocx(table([['', 'b']]) + para('') + para('over')), {}, 'x.docx')
  await paste(d, TWO, '0.0.0.0')
  d.ed.tracking = true
  await paste(d, TWO, '1')
  d.ed.tracking = false
  d.ed.pasteRich((d.ed.input.lastSel = { a: { pa: '6', o: 0 }, f: { pa: '6', o: 4 } }), { files: [], getData: (t: string) => (t === 'text/html' ? ol('e', ' start=3') + ol('f') : '') } as unknown as DataTransfer)
  await Bun.sleep(2)
  await d.settle()
  expect(await both(d)).toBe('[1.a 2.b t 1.c 2.d|b] 1.a 2.b t 1.c 2.d 3.e 1.f')
})

test('in a room both see the same, also when both paste at once and one goes on in the list of the other', async () => {
  const { a, b, shows } = await docxRoom(EMPTY + para('') + para('.'), shown)
  put(a.ed as Editor, TWO, '1')
  put(b.ed as Editor, ol('ef', ' type=a') + ol('gh', ' start=7'), '3')
  expect(await shows()).toBe('Top 1.a 2.b t 1.c 2.d End a.e b.f 7.g 8.h .')
  opEnter(b.ed, caret('5', 1))
  opInsert(b.ed, caret('6'), 'new')
  expect(await shows()).toBe('Top 1.a 2.b t 1.c 2.d 3.new End a.e b.f 7.g 8.h .')
  a.ed.undo()
  expect(await shows()).toContain('End a.e b.f 7.g 8.h .')
})

test('a copy that joins later, from a snapshot of the room, has the same lists and goes on in them', async () => {
  const src = await bareDocx(EMPTY)
  const hub = new CollabHub()
  const copies: { client: DocumentClient; collab: ReturnType<typeof startCollab>; ed: Editor; st: DocState }[] = []
  const join = async (name: string, base = 0) => {
    const client = await DocumentClient.open(src, { worker: false })
    const host = await docxHost(client)
    copies.push({ client, ed: host.editor, st: host.st, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name }, base }) })
  }
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await Bun.sleep(5)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  await join('Ann')
  await settle()
  put(copies[0].ed, ol('ab', ' type=I') + '<p>t</p>' + ol('cd', ' start=8'), '1')
  await settle()
  const server = await DocumentClient.open(src, { worker: false })
  const snap = await compact(server, { batches: hub.rooms.get('d')!.log })
  server.destroy()
  hub.snapshot('d', snap)
  await join('Bob', snap.seq)
  await settle()
  opEnter(copies[1].ed, caret('2', 1))
  opInsert(copies[1].ed, caret('3'), 'new')
  opEnter(copies[0].ed, caret('4', 1))
  await settle()
  const [a, b] = await Promise.all(copies.map(async (c) => [shown(c.st.blocks), await numbering(await c.client.call('save'))]))
  for (const c of copies) c.collab.close(), c.client.destroy()
  expect(a[0]).toBe('Top I.a II.b III.new t 8.c 9. 10.d End')
  expect(b).toEqual(a)
})

/** Ann and Bob do things at once: what both show, and that both hold the same file (a room stops a copy that does not) */
const agree = async (body: string, act: (a: Editor, b: Editor, shows: () => Promise<unknown>) => unknown) => {
  const { a, b, shows } = await docxRoom(body, shown)
  await act(a.ed as Editor, b.ed as Editor, shows)
  const now = await shows()
  const [x, y] = await Promise.all([a, b].map((c) => c.client.direct('collab.digest')))
  expect(y).toBe(x)
  expect([a, b].map((c) => c.collab.status)).toEqual(['live', 'live'])
  return now
}

describe('the copies of a room hold the same file', () => {
  const TWO_LINES = para('Top') + para('') + para('m') + para('') + para('End')
  test('two lists pasted at once', async () => {
    expect(await agree(TWO_LINES, (a, b) => (put(a, ol('ab', ' start=8'), '1'), put(b, ol('cd', ' start=5'), '3')))).toBe('Top 8.a 9.b m 5.c 6.d End')
  })
  test('a list with deeper levels, and one of another kind', async () => {
    const deep = '<ol start=8><li>a<ol type=A><li>x<ol><li>y</ol></ol></ol>'
    expect(await agree(TWO_LINES, (a, b) => (put(a, deep, '1'), put(b, ol('cd', ' type=i start=5'), '3')))).toBe('Top 8.a A.x i.y m v.c vi.d End')
  })
  test('pasted, undone and pasted again by one, while the other pastes', async () => {
    expect(await agree(TWO_LINES, async (a, b, shows) => {
      put(a, ol('ab', ' start=8'), '3')
      await shows()
      a.undo()
      put(b, ol('ef', ' start=3'), '1')
      await shows()
      put(a, ol('cd', ' type=a start=2'), '4')
    })).toBe('Top 3.e 4.f m b.c c.d End')
  })
  test('"Restart at 1" by both at once', async () => {
    const at = (ed: Editor, pa: string) => ((ed.input as unknown as { sel(): unknown }).sel = () => caret(pa), ed.restartList())
    const { a, b, shows } = await docxRoom([...'abcdef'].map((x) => item(x)).join(''), shown, listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'))
    at(a.ed as Editor, '4')
    at(b.ed as Editor, '2')
    expect(await shows()).toBe('1.a 2.b 1.c 2.d 3.e 4.f')
    const [x, y] = await Promise.all([a, b].map((c) => c.client.direct('collab.digest')))
    expect(y).toBe(x)
  })
  test('lists pasted below and then above: the room’s snapshot is that document', async () => {
    const src = await bareDocx(TWO_LINES)
    const hub = new CollabHub()
    const client = await DocumentClient.open(src, { worker: false })
    const host = await docxHost(client)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name: 'Ann' } })
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await Bun.sleep(3)
        if (i > 2 && !collab.pending && !host.editor.busy && collab.status === 'live') return
      }
      throw new Error('did not settle')
    }
    await settle()
    put(host.editor, ol('ab', ' start=8') + '<p>t</p>' + ol('cd', ' start=5'), '3')
    await settle()
    put(host.editor, ol('ef', ' start=3') + '<p>u</p>' + ol('gh', ' type=I'), '1')
    await settle()
    const server = await DocumentClient.open(src, { worker: false })
    const snap = await compact(server, { batches: hub.rooms.get('d')!.log, fresh: () => DocumentClient.open(src, { worker: false }) })
    expect(snap.seq).toBeGreaterThan(0)
    collab.close(), client.destroy(), server.destroy()
  })
})

test('the lists of a saved file are numbered by where they stand', async () => {
  const d = await open(await bareDocx(para('Top') + para('') + para('m') + para('') + para('End')), {}, 'a.docx')
  await paste(d, ol('ab', ' start=8'), '3')
  await paste(d, ol('cd', ' start=5'), '1')
  expect(await both(d)).toBe('Top 5.c 6.d m 8.a 9.b End')
  const zip = await zipOf((await d.client.call('save')) as Blob)
  expect(ids(await zip.text('word/document.xml'), 'numId', 'val')).toEqual(['3', '3', '4', '4'])
  expect([...(await zip.text('word/numbering.xml')).matchAll(/<w:num w:numId="(\d+)".*?<w:startOverride w:val="(\d+)"/g)].map((m) => m.slice(1))).toEqual([['3', '5'], ['4', '8']])
})

describe('a copy of our own, pasted as HTML', () => {
  const NUM = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
  /** what the clipboard has of the paragraphs `from` to `to` */
  const copied = (d: Doc, from: string, to: string, len = 1) => {
    const m = new Map<string, string>()
    d.ed.copy({ a: { pa: from, o: 0 }, f: { pa: to, o: len } }, { setData: (t: string, v: string) => m.set(t, v), getData: (t: string) => m.get(t) ?? '' } as unknown as DataTransfer, false)
    return m.get('text/html')!
  }
  const LIST = [...'abcd'].map((x) => item(x)).join('') + para('t') + para('') + para('End')
  for (const [name, from, to, want] of [
    ['from item 2', '1', '2', '1.a 2.b 3.c 4.d t 5.b 6.c End'],
    ['from item 1', '0', '1', '1.a 2.b 3.c 4.d t 5.a 6.b End'],
  ]) test(`${name}: it goes on in the list`, async () => {
    const d = await open(await bareDocx(LIST, NUM), {}, 'a.docx')
    await paste(d, copied(d, from, to), '5')
    expect(await both(d)).toBe(want)
  })
  test('from item 2, into an empty line inside the list', async () => {
    const d = await open(await bareDocx(item('a') + item('b') + item('c') + para('') + item('d'), NUM), {}, 'a.docx')
    await paste(d, copied(d, '1', '2'), '3')
    expect(await both(d)).toBe('1.a 2.b 3.c 4.b 5.c 6.d')
  })
  test('from item 2, with a paragraph between two items: what follows it goes on too', async () => {
    const d = await open(await bareDocx(item('a') + item('b') + para('t') + item('c') + item('d') + para(''), NUM), {}, 'a.docx')
    await paste(d, copied(d, '1', '4'), '5')
    expect(await both(d)).toBe('1.a 2.b t 3.c 4.d 5.b t 6.c 7.d')
  })
  test('from an item in the middle, with another list behind it: it goes on, and that one begins at its own number', async () => {
    const LISTS = (() => {
      const level = (n: number, fmt: string) => `<w:lvl w:ilvl="${n}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="%${n + 1}."/><w:pPr><w:ind w:left="${720 * (n + 1)}" w:hanging="360"/></w:pPr></w:lvl>`
      const { rels, types } = NUM
      const num = (id: number, more = '') => `<w:num w:numId="${id}"><w:abstractNumId w:val="0"/>${more}</w:num>`
      return { rels, types, files: { 'word/numbering.xml': wordPart('numbering', `<w:abstractNum w:abstractNumId="0">${level(0, 'decimal')}${level(1, 'lowerRoman')}</w:abstractNum>${num(1)}${[2, 3].map((n) => num(n, '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>')).join('')}`) } }
    })()
    const of = (text: string, list = 1, level = 0) => para(text, `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="${list}"/></w:numPr>`)
    const two = await open(await bareDocx(of('a') + of('b') + of('c') + para('u') + of('d', 2) + para('t') + para('') + para('End'), LISTS), {}, 'a.docx')
    await paste(two, copied(two, '2', '4'), '6')
    expect(await both(two)).toBe('1.a 2.b 3.c u 1.d t 2.c u 1.d End')
    const deep = await open(await bareDocx(of('a') + of('b') + of('x', 1, 1) + of('c') + para('') + of('d') + para('End'), LISTS), {}, 'a.docx')
    await paste(deep, copied(deep, '1', '3'), '4')
    expect(await both(deep)).toBe('1.a 2.b i.x 3.c 4.b i.x 5.c 6.d End')
    // (all of such a list: it is one of its own)
    const all = await open(await bareDocx(of('a', 2) + of('b', 2) + of('x', 2, 1) + of('c', 2) + para('u') + of('d', 3) + para('') + para('End'), LISTS), {}, 'a.docx')
    await paste(all, copied(all, '0', '5'), '6')
    expect(await both(all)).toBe('1.a 2.b i.x 3.c u 1.d 1.a 2.b i.x 3.c u 1.d End')
  })
  test('into another document: a whole list from 8 begins at 8, a part of one at 1', async () => {
    const from = await open(await bareDocx(EMPTY), {}, 'a.docx')
    await paste(from, ol('abc', ' start=8'), '1')
    const [whole, part] = [copied(from, '1', '3'), copied(from, '2', '3')]
    for (const [html, want] of [[whole, 'Top 8.a 9.b 10.c End'], [part, 'Top 1.b 2.c End']]) {
      const d = await open(await bareDocx(EMPTY), {}, 'b.docx')
      await paste(d, html, '1')
      expect(await both(d)).toBe(want)
    }
  })
})

test('a list whose format is a choice of two (Word’s `001, 002, …`) gets one format, not a second beside it', async () => {
  const choice = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="001, 002, 003, ..."/></mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>'
  const d = await open(await bareDocx(item('x') + para('') + para('End'), listParts(`${choice}<w:lvlText w:val="%1."/>`)), {}, 'a.docx')
  await paste(d, ol('ab', ' type=A start=3'), '1')
  expect(shown(d.st.blocks)).toContain('C.a D.b')
  const xml = await numbering((await d.client.call('save')) as Blob)
  const made = [...xml.matchAll(/<w:lvlOverride[^]*?<\/w:lvlOverride>/g)].map((m) => m[0])
  expect(made).toHaveLength(1)
  expect(made[0].match(/<w:numFmt/g)).toHaveLength(1)
  expect(made[0]).not.toContain('AlternateContent')
})

describe('an HTML file, an item with a number of its own deleted: the next one keeps the number shown, in the file too', () => {
  const file = (body: string) => open(new Blob([body]), {}, 'x.html')
  type At = [pa: string, o: number]
  for (const [name, page, from, to, more, want] of [
    ['in the middle', '<ol>\n<li>a</li>\n<li value="4">b</li>\n<li>c</li>\n<li>d</li>\n</ol>\n', ['0', 1], ['1', 1], '', '1.a 4.c 5.d'],
    ['the first', '<ol>\n<li value="4">a</li>\n<li>b</li>\n<li>c</li>\n</ol>\n<p>t</p>\n', ['0', 0], ['1', 0], '', '4.b 5.c t'],
    ['two of them', '<ol>\n<li>a</li>\n<li value="4">b</li>\n<li value="7">c</li>\n<li>d</li>\n</ol>\n', ['0', 1], ['2', 1], '', '1.a 7.d'],
    ['one, where the next has its own', '<ol>\n<li>a</li>\n<li value="4">b</li>\n<li value="9">c</li>\n</ol>\n', ['0', 1], ['1', 1], '', '1.a 9.c'],
    ['with a list in the item before', '<ol>\n<li>a\n<ol>\n<li>x</li>\n</ol></li>\n<li value="4">b</li>\n<li>c</li>\n</ol>\n', ['1', 1], ['2', 1], '', '1.a 1.x 4.c'],
    ['and a new item typed after the next one', '<ol>\n<li>a</li>\n<li value="4">b</li>\n<li>c</li>\n<li>d</li>\n</ol>\n', ['0', 1], ['1', 1], 'new', '1.a 4.c 5.new 6.d'],
    ['its text put in the place of one with another number', '<ol start="3">\n<li>a</li>\n<li>b</li>\n<li value="8">c</li>\n<li>d</li>\n</ol>\n', ['1', 0], ['2', 0], '', undefined],
    ['from one list into the next', '<ol>\n<li>a</li>\n<li value="5">b</li>\n</ol>\n<p>t</p>\n<ol>\n<li>c</li>\n<li>d</li>\n</ol>\n', ['1', 0], ['3', 0], '', undefined],
    ['one without a number of its own', '<ol>\n<li>a</li>\n<li>b</li>\n<li>c</li>\n</ol>\n', ['0', 1], ['1', 1], '', '1.a 2.c'],
  ] as [string, string, At, At, string, string | undefined][]) test(name, async () => {
    const d = await file(page)
    opDelete(d.ed, { a: { pa: from[0], o: from[1] }, f: { pa: to[0], o: to[1] } })
    if (more) {
      opEnter(d.ed, caret('1', 1))
      opInsert(d.ed, caret('2'), more)
    }
    await d.settle()
    const plain = (x: Block[]) => shown(x).replace(/a\.x/, '1.x')
    // (undefined: which list the text of the item goes to is the deletion's to say; the file has what is shown)
    const now = plain(d.st.blocks)
    if (want) expect(now).toBe(want)
    const { text, lost } = await saveHtml(page, d.st.blocks, (t) => docxBodyHtml([t]), new Map(), async (t) => (await file(t)).st.blocks)
    expect(lost).toEqual([])
    expect(plain((await file(text)).st.blocks)).toBe(now)
    // (nothing is said that need not be)
    if (!/value/.test(page)) expect(text).not.toContain('value')
  })
})

test('files: an HTML file and a mail read the number of an item and Word’s lists too, and one saved as itself has them', async () => {
  const file = (body: string) => open(new Blob([`<html><body>${body}</body></html>`]), {}, 'x.html')
  expect(shown((await file('<ol><li>a</li><li value="4">b</li><li>c</li></ol>')).st.blocks)).toBe('1.a 4.b 5.c')
  expect(shown((await file(word(1, 1, '1.', 'a') + '<p>t</p>' + word(1, 1, '2.', 'b') + word(2, 1, '1.', 'c'))).st.blocks)).toBe('1.a t 2.b 1.c')
  const page = '<p>x</p>\n<p>y</p>\n'
  const d = await file(page)
  await paste(d, '<p>.</p>' + ol('ab', ' type=I') + ol('cd', ' start=8') + '<ol><li>e</li><li value=4>f</li></ol><p>.</p>', '0', 1)
  // (its lists are read without their kind of number, and shown so)
  const want = 'x. 1.a 2.b 8.c 9.d 1.e 4.f . y'
  expect(shown(d.st.blocks)).toBe(want)
  const { text, lost } = await saveHtml(page, d.st.blocks, (t) => docxBodyHtml([t]), new Map(), async (t) => (await file(t)).st.blocks)
  expect([text.replace(/\s*\n\s*/g, ''), lost]).toEqual(['<p>x.</p><ol><li>a</li><li>b</li></ol><ol start="8"><li>c</li><li>d</li></ol><ol><li>e</li></ol><ol start="4"><li>f</li></ol><p>.</p><p>y</p>', []])
  expect(shown((await file(text)).st.blocks)).toBe(want)
})

test('two lists pasted into a list of an HTML file, and one from 4 into its bullets, are saved with the numbers shown', async () => {
  const file = (body: string) => open(new Blob([body]), {}, 'x.html')
  for (const [page, html, want] of [
    ['<ol>\n<li>x</li>\n<li>y</li>\n</ol>\n', ol('ab') + ol('cd'), '1.xa 2.b 1.c 2.d 1.y'],
    ['<ul>\n<li>x</li>\n</ul>\n', ol('ab', ' start=4'), '4.xa 5.b'],
  ]) {
    const d = await file(page)
    await paste(d, html, '0', 1)
    const { text } = await saveHtml(page, d.st.blocks, (t) => docxBodyHtml([t]), new Map(), async (t) => (await file(t)).st.blocks)
    expect([shown(d.st.blocks), shown((await file(text)).st.blocks)]).toEqual([want, want])
  }
})

test('a Markdown file: the numbers are saved; it has no letters, and shows none', async () => {
  const d = await open(new Blob(['Top\n\nEnd\n']), {}, 'x.md')
  await paste(d, '<p></p>' + ol('ab') + '<p>t</p>' + ol('cd', ' type=A start=8'), '0', 3)
  const { text } = saveMarkdown((await d.client.call('plain.source')) as string, d.st.blocks)
  expect(shown(d.st.blocks)).toContain('t 8.c 9.d End')
  expect(shown((await open(new Blob([text]), {}, 'x.md')).st.blocks)).toBe(shown(d.st.blocks))
})

test('a number is read as what writes it', () => {
  // (letters begin again after 780: what 2027 has is 467 as well)
  for (const fmt of ['decimal', 'decimalZero', 'lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman']) for (const n of [1, 2, 4, 9, 10, 26, 27, 40, 53, 99, 100, 399, 780, 2027]) expect([fmt, n, readNumber(formatNumber(n, fmt), fmt)]).toEqual([fmt, n, /Letter$/.test(fmt) && n > 780 ? 467 : n])
  for (const [text, fmt] of [['iiii', 'lowerRoman'], ['ab', 'lowerLetter'], ['01', 'decimal'], ['1a', 'decimal'], ['99999', 'decimal'], ['', 'decimal'], ['II', 'lowerRoman']]) expect(readNumber(text, fmt)).toBeUndefined()
  expect(markerNumber('i.')).toEqual({ n: 1, fmt: 'lowerRoman' })
  expect(markerNumber('i.', { n: 8, fmt: 'lowerLetter' })).toEqual({ n: 9, fmt: 'lowerLetter' })
  expect(markerNumber('(C)')).toEqual({ n: 3, fmt: 'upperLetter' })
  expect(markerNumber('xviii.')).toEqual({ n: 18, fmt: 'lowerRoman' })
  for (const none of ['·', 'o', '1.1.', '', '§', 'word)']) expect(markerNumber(none)).toBeUndefined()
})

test('random lists: each item has the number it has on the page, in the document and in the saved file', async () => {
  let seed = 11
  const rnd = (n: number) => {
    seed = (Math.imul(seed ^ (seed >>> 15), 2246822519) + 0x6d2b79f5) | 0
    return ((seed ^ (seed >>> 13)) >>> 0) % n
  }
  const KINDS = { a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman', 1: 'decimal' } as const
  for (let round = 0; round < 80; round++) {
    const want: string[] = []
    const list = (level: number): string => {
      if (!rnd(4)) return `<ul>${Array.from({ length: 1 + rnd(2) }, () => (want.push('•'), `<li>x${level < 3 && !rnd(3) ? list(level + 1) : ''}</li>`)).join('')}</ul>`
      const type = rnd(3) ? undefined : (Object.keys(KINDS)[rnd(5)] as keyof typeof KINDS)
      const fmt = type ? KINDS[type] : ['decimal', 'lowerLetter', 'lowerRoman'][level % 3]
      const start = rnd(4) ? undefined : rnd(30)
      let n = (start ?? 1) - 1
      const items = Array.from({ length: 1 + rnd(4) }, () => {
        const value = rnd(6) ? undefined : rnd(12)
        want.push(`${formatNumber((n = value ?? n + 1), fmt)}.`)
        return `<li${value === undefined ? '' : ` value="${value}"`}>x${level < 3 && !rnd(3) ? list(level + 1) : ''}</li>`
      }).join('')
      return `<ol${type ? ` type="${type}"` : ''}${start === undefined ? '' : ` start="${start}"`}>${items}</ol>`
    }
    const html = Array.from({ length: 1 + rnd(4) }, () => (rnd(2) ? (want.push('t'), '<p>t</p>') : '') + list(0)).join('')
    const d = await open(await bareDocx(EMPTY), {}, 'x.docx')
    await paste(d, html, '1')
    const now = (await both(d)).split(' ').slice(1, -1).map((x) => x.replace(/x$/, '').replace(/[◦▪]/, '•'))
    expect([html, now.join(' ')]).toEqual([html, want.join(' ')])
    closeAll()
  }
}, 60_000)
