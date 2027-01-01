/** Text that is cut takes its bookmarks along to where it is pasted, as in Word: what refers to a heading finds it where it was moved */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'
import { problems } from './docx-valid'

const clients: DocumentClient[] = []
afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

/** the text each range of `xml` is around, struck out or not, `/` for the end of a paragraph; one end alone, or a second one, is an error */
function marks(xml: string, kind = 'bookmark'): Record<string, string> {
  const out: Record<string, string> = {}
  const open = new Map<string, [name: string, from: number]>()
  for (const m of xml.matchAll(new RegExp(`<w:${kind}(Start|End) w:id="(\\d+)"(?: w:(?:name|ed)="([^"]*)")?/>`, 'g'))) {
    const [, end, id, name] = m
    if (end === 'Start') {
      if (name in out || open.has(id)) throw new Error(`${name} is there twice`)
      open.set(id, [name, m.index])
      continue
    }
    const of = open.get(id)
    if (!of) throw new Error(`an end without a start: ${m[0]}`)
    open.delete(id)
    out[of[0]] = [...xml.slice(of[1], m.index).matchAll(/<w:(?:t|delText)(?: [^>]*)?>([^<]*)|<\/w:p>/g)].map((t) => t[1] ?? '/').join('')
  }
  if (open.size) throw new Error(`a start without an end: ${[...open.values()].map((x) => x[0])}`)
  return out
}

/** the text with its bookmarks, `/` for the end of a paragraph */
const said = (xml: string) =>
  [...xml.matchAll(/<w:bookmarkStart [^>]*w:name="(\w+)"\/>|<w:bookmark(End) [^>]*>|<w:t(?: [^>]*)?>([^<]*)|<\/w:p>/g)].map(([, name, end, text]) => (name ? `[${name}:` : end ? ']' : (text ?? '/'))).join('')

/** the clipboard of the system */
const clipboard = () => {
  const held = new Map<string, string>()
  return { files: [], items: [], get types() { return [...held.keys()] }, setData: (k: string, v: string) => void held.set(k, v), getData: (k: string) => held.get(k) ?? '' } as unknown as DataTransfer
}

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  const settle = async () => {
    await Bun.sleep(1)
    while (ed.busy) await Bun.sleep(1)
  }
  const file = async () => (await settle(), client.call('save'))
  const xml = async () => {
    const out = await (await ZipArchive.open(new BlobSource(await file()))).text('word/document.xml')
    expect(problems(out)).toEqual([])
    return out
  }
  return { client, st, ed, settle, file, xml, clip: clipboard(), marks: async () => marks(await xml()) }
}
type Doc = Awaited<ReturnType<typeof load>>
type Act = (d: Doc) => void

const at = (d: Doc, pa: string, a: number, end = pa, b = a): Sel => (d.ed.input.lastSel = { a: { pa, o: a }, f: { pa: end, o: b } })
const cut = (pa: string, o: number, end: string, to: number): Act => (d) => void d.ed.copy(at(d, pa, o, end, to), d.clip, true)
const copy = (pa: string, o: number, end: string, to: number): Act => (d) => void d.ed.copy(at(d, pa, o, end, to), d.clip, false)
const paste = (pa: string, o: number, end = pa, to = o): Act => (d) => void d.ed.pasteRich(at(d, pa, o, end, to), d.clip)
const undo: Act = (d) => d.ed.undo()
const track = (on: boolean): Act => (d) => void d.ed.setTracking(on)
const type = (pa: string, o: number, text: string): Act => (d) => opInsert(d.ed, at(d, pa, o), text)
const erase = (pa: string, o: number, end: string, to: number): Act => (d) => opDelete(d.ed, at(d, pa, o, end, to))
const enter = (pa: string, o: number): Act => (d) => opEnter(d.ed, at(d, pa, o))
const back = (pa: string): Act => (d) => opBackspace(d.ed, at(d, pa, 0))
const bold = (pa: string, o: number, end: string, to: number): Act => (d) => (at(d, pa, o, end, to), d.ed.toggle('b'))
const centred = (pa: string): Act => (d) => (at(d, pa, 0), d.ed.setPara({ align: 'center' }, { align: 'center' }))
/** what is dragged to another place */
const drag = (pa: string, o: number, end: string, to: number, into: string, place: number): Act => (d) => {
  const g = globalThis as { DataTransfer?: unknown }
  const was = g.DataTransfer
  g.DataTransfer = function () { return clipboard() }
  ;(d.ed.input as unknown as { move(src: Sel, to: { pa: string; o: number }, copy: boolean): void }).move(at(d, pa, o, end, to), { pa: into, o: place }, false)
  g.DataTransfer = was
}

const BOLD = '<w:rPr><w:b/></w:rPr>'
const r = (text: string, pr = '') => `<w:r>${pr}<w:t xml:space="preserve">${text}</w:t></w:r>`
const S = (name = 'x', id = 1) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`
const E = (id = 1) => `<w:bookmarkEnd w:id="${id}"/>`
const p = (inner: string, style = '') => `<w:p>${style && `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${inner}</w:p>`
const table = (...rows: string[][]) => `<w:tbl><w:tblPr/><w:tblGrid>${rows[0].map(() => '<w:gridCol w:w="3000"/>').join('')}</w:tblGrid>${rows.map((row) => `<w:tr>${row.map((x) => `<w:tc><w:tcPr/>${x}</w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`

/** an introduction, a heading with the bookmark a cross-reference names, its text, a paragraph more and an empty one */
const DOC = p(r('Intro')) + p(S() + r('Delivery') + E(), 'Heading1') + p(r('Body')) + p(r('See above')) + p('')
/** a table with a bookmark in each cell of its first row, and nothing in the second */
const CELLS = p(r('Intro')) + table([p(S() + r('one') + E()), p(S('y', 2) + r('two') + E(2))], [p(''), p('')]) + p('')
/** a word with a bookmark in a sentence, and another sentence */
const WORD = p(r('see ') + S() + r('rules', BOLD) + E() + r(' now')) + p(r('hello world')) + p('')
/** the same with the bookmark at the end of the line */
const LAST = p(r('see ') + S() + r('rules', BOLD) + E()) + p(r('hello world')) + p('')
/** a bookmark from the second paragraph to the fifth: bb[cc / dd / eeffgg / hh]ii */
const OVER = p(r('aa')) + p(r('bb') + S() + r('cc')) + p(r('dd')) + p(r('ee') + r('ff') + r('gg')) + p(r('hh') + E() + r('ii')) + p(r('jj')) + p(r('kk'))

/** a line with a bookmark, between two with one around a word of theirs */
const TWO = p(r('a') + S('y', 2) + r('bb', BOLD) + E(2) + r('c')) + p(S() + r('Delivery') + E()) + p(r('a') + S('z', 3) + r('dd', BOLD) + E(3) + r('c')) + p('')
/** one over three lines, with another around its first word: aa / bbcc / dd */
const THREE = p(r('zero')) + p(S('m', 1) + S('n', 2) + r('aa') + E(2)) + p(r('bb') + r('cc', BOLD)) + p(r('dd') + E(1)) + p(r('end'))
/** one over a page break in its paragraph: one | two */
const BROKEN = p(S() + r('one') + '<w:r><w:br w:type="page"/></w:r>' + r('two') + E()) + p(r('end'))
/** one that begins in a cell and ends in a table in that cell, which is not edited: Title / inner */
const NESTED = p(r('Intro')) + table([p(S() + r('Title')) + table([p(E() + r('inner'))]) + p('')]) + p('')
/** one that ends in the line before another: zero [moved] / [aa / bb]cc / dd[ee] */
const AFTER = p(r('zero ') + S() + r('moved') + E()) + p(S('m', 2) + r('aa')) + p(r('bb') + E(2) + r('cc', BOLD)) + p(r('dd') + S('y', 3) + r('ee', BOLD) + E(3)) + p(r('end'))

/** its first and its last paragraph put before all: hhii / bb[cc / aa / dd / eeffgg / jj / kk */
const ENDS_OFF = [cut('1', 0, '2', 0), paste('0', 0), cut('4', 0, '5', 0), paste('0', 0)]

type Case = [name: string, body: string, acts: Act[], want: Record<string, string>]
const GOES: Case[] = [
  ['the text of a heading, to an empty line', DOC, [cut('1', 0, '1', 8), paste('4', 0)], { x: 'Delivery' }],
  ['a section from its first letter to its last', DOC, [cut('1', 0, '2', 4), paste('3', 0)], { x: 'Delivery' }],
  ['a section with its last paragraph end', DOC, [cut('1', 0, '3', 0), paste('2', 0)], { x: 'Delivery' }],
  ['the heading with its paragraph end', DOC, [cut('1', 0, '2', 0), paste('3', 0)], { x: 'Delivery' }],
  ['the text of a heading, behind other text', DOC, [cut('1', 0, '1', 8), paste('3', 9)], { x: 'Delivery' }],
  ['before other text', DOC, [cut('1', 0, '1', 8), paste('3', 0)], { x: 'Delivery' }],
  ['between other text', DOC, [cut('1', 0, '1', 8), paste('3', 4)], { x: 'Delivery' }],
  ['a section behind other text', DOC, [cut('1', 0, '2', 4), paste('2', 9)], { x: 'Delivery' }],
  ['a section before other text', DOC, [cut('1', 0, '2', 4), paste('0', 0)], { x: 'Delivery' }],
  ['a section between other text', DOC, [cut('1', 0, '2', 4), paste('0', 2)], { x: 'Delivery' }],
  ['a paragraph with its end, behind text of the same look', p(S() + r('one') + E()) + p(r('two')) + p(r('three')), [cut('0', 0, '1', 0), paste('0', 3)], { x: 'one' }],
  ['back in its place', DOC, [cut('1', 0, '1', 8), paste('1', 0)], { x: 'Delivery' }],
  ['a section back in its place', DOC, [cut('1', 0, '2', 4), paste('1', 0)], { x: 'Delivery' }],
  ['over selected text', DOC, [cut('1', 0, '1', 8), paste('3', 0, '3', 9)], { x: 'Delivery' }],
  ['a word of a sentence, to an empty line', WORD, [cut('0', 4, '0', 9), paste('2', 0)], { x: 'rules' }],
  ['into another sentence', WORD, [cut('0', 4, '0', 9), paste('1', 6)], { x: 'rules' }],
  ['into a line that was typed', WORD, [type('2', 0, 'ab'), cut('0', 4, '0', 9), paste('2', 1)], { x: 'rules' }],
  ['into the second half of a line', WORD, [enter('1', 5), cut('0', 4, '0', 9), paste('2', 3)], { x: 'rules' }],
  ['to another place of its own sentence', WORD, [cut('0', 4, '0', 9), paste('0', 8)], { x: 'rules' }],
  ['to the start of its own sentence', WORD, [cut('0', 4, '0', 9), paste('0', 0)], { x: 'rules' }],
  ['with text around it', WORD, [cut('0', 2, '0', 11), paste('1', 11)], { x: 'rules' }],
  ['the sentence', WORD, [cut('0', 0, '0', 13), paste('1', 0)], { x: 'rules' }],
  ['before a word that has one', p(S('a', 1) + r('one') + E(1)) + p(r('two ') + S('b', 2) + r('three', BOLD) + E(2) + r(' four')), [cut('0', 0, '0', 3), paste('1', 2)], { a: 'one', b: 'three' }],
  ['into a word that has one', p(S('a', 1) + r('one') + E(1)) + p(r('two ') + S('b', 2) + r('three', BOLD) + E(2) + r(' four')), [cut('0', 0, '0', 3), paste('1', 6)], { a: 'one', b: 'thonereeh'.slice(0, 2) + 'one' + 'ree' }],
  ['two around one another', p(S('o', 1) + r('one ') + S('i', 2) + r('two', BOLD) + E(2) + r(' three') + E(1)) + p(''), [cut('0', 0, '0', 13), paste('1', 0)], { o: 'one two three', i: 'two' }],
  ['the inner of two', p(S('o', 1) + r('one ') + S('i', 2) + r('two', BOLD) + E(2) + r(' three') + E(1)) + p(''), [cut('0', 4, '0', 7), paste('1', 0)], { o: 'one  three', i: 'two' }],
  ['two around the same text', p(S('a', 1) + S('b', 2) + r('one') + E(2) + E(1)) + p(''), [cut('0', 0, '0', 3), paste('1', 0)], { a: 'one', b: 'one' }],
  ['a heading that begins a bookmark of its section too', p(S('o', 1) + S('i', 2) + r('Title') + E(2)) + p(r('Body') + E(1)) + p(''), [cut('0', 0, '0', 5), paste('2', 0)], { o: '/Body', i: 'Title' }],
  ['a word that ends a longer one too', p(r('a ') + S('o', 1) + r('b ') + S('i', 2) + r('cd', BOLD) + E(2) + E(1)) + p(''), [cut('0', 4, '0', 6), paste('1', 0)], { o: 'b ', i: 'cd' }],
  // (as Google Docs marks a heading)
  ['one with nothing in it before the text', p(S() + E() + r('Title')) + p(r('ab')), [cut('0', 0, '0', 5), paste('1', 1)], { x: '' }],
  ['over two paragraphs', p(r('a ') + S() + r('bc')) + p(r('de') + E() + r(' f')) + p(''), [cut('0', 2, '1', 2), paste('1', 0)], { x: 'bc/de' }],
  ['over two paragraphs, all of them', p(S() + r('bc')) + p(r('de') + E()) + p(''), [cut('0', 0, '1', 2), paste('1', 0)], { x: 'bc/de' }],
  ['over more, into a line', OVER, [cut('1', 2, '4', 2), paste('3', 1)], { x: 'cc/dd/eeffgg/hh' }],
  ['one that ends where the next paragraph begins', p(S() + r('one')) + p(E() + r('two')) + p(r('three')), [cut('0', 0, '1', 0), paste('1', 0)], { x: 'one' }],
  ['out of a cell', table([p(S() + r('one') + E()), p(r('two'))]) + p(r('z')) + p(''), [cut('0.0.0.0', 0, '0.0.0.0', 3), paste('2', 0)], { x: 'one' }],
  ['into a cell', DOC + table([p(r('one')), p('')]) + p(''), [cut('1', 0, '1', 8), paste('5.0.1.0', 0)], { x: 'Delivery' }],
  ['a section into a cell', DOC + table([p(r('one')), p('')]) + p(''), [cut('1', 0, '3', 0), paste('3.0.1.0', 0)], { x: 'Delivery' }],
  ['a table', p(r('a')) + table([p(S() + r('one') + E()), p(r('two'))]) + p(r('b')) + p(''), [cut('0', 0, '2', 1), paste('1', 0)], { x: 'one' }],
  ['cells into other cells', CELLS, [cut('1.0.0.0', 0, '1.0.1.0', 3), paste('1.1.0.0', 0)], { x: 'one', y: 'two' }],
  ['more cells than the table has', CELLS, [cut('1.0.0.0', 0, '1.0.1.0', 3), paste('1.1.1.0', 0)], { x: 'one', y: 'two' }],
  ['cells back in their place', CELLS, [cut('1.0.0.0', 0, '1.0.1.0', 3), paste('1.0.0.0', 0)], { x: 'one', y: 'two' }],
  ['cells to a line', CELLS, [cut('1.0.0.0', 0, '1.0.1.0', 3), paste('2', 0)], { x: 'one', y: 'two' }],
  ['dragged to another line', DOC, [drag('1', 0, '1', 8, '4', 0)], { x: 'Delivery' }],
  ['a section dragged up', DOC, [drag('1', 0, '2', 4, '0', 0)], { x: 'Delivery' }],
  ['a word dragged into another sentence', WORD, [drag('0', 4, '0', 9, '1', 5)], { x: 'rules' }],
  ['the line it was in joined to the one before', DOC, [cut('1', 0, '1', 8), back('1'), paste('3', 0)], { x: 'Delivery' }],
  ['the line it was in deleted', DOC, [cut('1', 0, '1', 8), erase('0', 5, '2', 0), paste('1', 0)], { x: 'Delivery' }],
  ['its first half, and then what was left of it', OVER, [cut('1', 2, '3', 0), paste('0', 1), cut('3', 2, '4', 2), paste('4', 0)], { x: 'eeffgg/hh' }],
  ['its first paragraphs, and then what was left of it', OVER, [cut('1', 0, '3', 0), paste('0', 0), cut('3', 0, '4', 2), paste('4', 0)], { x: 'eeffgg/hh' }],
  ['its last paragraph, and then what was left of it', OVER, [cut('4', 0, '5', 0), paste('5', 0), cut('1', 0, '4', 0), paste('0', 0)], { x: 'cc/dd/eeffgg' }],
  ['its last paragraph, pasted nowhere, and then what was left of it', OVER, [cut('4', 0, '5', 0), cut('1', 0, '4', 0), paste('0', 0)], { x: 'cc/dd/eeffgg' }],
  ['its first and its last paragraph, and then what was left of it', OVER, [...ENDS_OFF, cut('3', 0, '5', 0), paste('0', 0)], { x: 'dd/eeffgg' }],
  ['what was left of it deleted first', p(S() + r('ab') + E() + r(' c')) + p(''), [erase('0', 0, '0', 1), cut('0', 0, '0', 1), paste('1', 0)], { x: 'b' }],
  ['into the line after a deleted one that another bookmark ended in', AFTER, [erase('2', 0, '3', 0), cut('0', 5, '0', 10), paste('2', 2)], { x: 'moved', m: 'aa/', y: 'ee' }],
  ['behind the text of that line', AFTER, [erase('2', 0, '3', 0), cut('0', 5, '0', 10), paste('2', 4)], { x: 'moved', m: 'aa/', y: 'ee' }],
]
const STAYS: Case[] = [
  ['half of its text', WORD, [cut('0', 6, '0', 9), paste('2', 0)], { x: 'ru' }],
  ['half of its text and what is before it', WORD, [cut('0', 0, '0', 6), paste('2', 0)], { x: 'les' }],
  ['half of a heading', DOC, [cut('1', 0, '1', 3), paste('4', 0)], { x: 'ivery' }],
  ['one of two paragraphs', p(S() + r('bc')) + p(r('de') + E()) + p(r('z')) + p(''), [cut('0', 0, '1', 0), paste('2', 0)], { x: 'de' }],
  ['the text of one of two paragraphs', p(S() + r('bc')) + p(r('de') + E()) + p(r('z')) + p(''), [cut('0', 0, '0', 2), paste('3', 0)], { x: '/de' }],
  ['a paragraph with its end and one of its own', p(r('a')) + p(r('b ') + S() + r('bb', BOLD)) + p(S('y', 2) + r('cc') + E() + E(2) + r(' dd', BOLD)) + p(r('e')), [cut('2', 0, '3', 0), paste('0', 0)], { x: 'bb', y: 'cc' }],
  ['its first paragraphs, put before it', OVER, [cut('1', 0, '3', 0), paste('0', 0)], { x: 'eeffgg/hh' }],
  ['its last paragraph, put behind it', OVER, [cut('4', 0, '5', 0), paste('5', 0)], { x: 'cc/dd/eeffgg' }],
  ['its start and some of its text, put behind it', OVER, [cut('1', 0, '3', 2), paste('4', 1)], { x: 'ffgg/hh' }],
  ['its end and some of its text, put behind it', OVER, [cut('3', 4, '5', 2), paste('4', 1)], { x: 'cc/dd/eeff' }],
  ['its first paragraph, put into it', OVER, [cut('1', 0, '2', 0), paste('2', 0)], { x: 'dd/bbcc/eeffgg/hh' }],
  ['its first paragraph, put back', OVER, [cut('1', 0, '2', 0), paste('1', 0)], { x: 'cc/dd/eeffgg/hh' }],
  ['its start and some of its text, put back', OVER, [cut('1', 0, '3', 2), paste('1', 0)], { x: 'cc/dd/eeffgg/hh' }],
  ['some of its text from the start, put back', OVER, [cut('1', 2, '3', 2), paste('1', 2)], { x: 'cc/dd/eeffgg/hh' }],
  ['its end and some of its text, put back', OVER, [cut('3', 4, '5', 2), paste('3', 4)], { x: 'cc/dd/eeffgg/hh' }],
  ['its first and its last paragraph, and then one of the two between', OVER, [...ENDS_OFF, cut('3', 0, '4', 0), paste('0', 0)], { x: 'eeffgg' }],
  ['its first paragraph, and then the next, each put back', OVER, [cut('1', 0, '2', 0), paste('0', 0), cut('2', 0, '3', 0), paste('2', 0)], { x: 'dd/eeffgg/hh' }],
  ['cut in two by Enter, the first line moved', WORD, [enter('0', 6), cut('0', 0, '1', 0), paste('2', 0)], { x: 'les' }],
  ['cut in two by Enter, the second line moved', WORD, [enter('0', 6), cut('1', 0, '2', 0), paste('0', 0)], { x: 'ru' }],
  ['cut in two by Enter, the second line put back', WORD, [enter('0', 6), cut('1', 0, '2', 0), paste('1', 0)], { x: 'ru/les' }],
  ['all its text but the second half of a line that Enter cut in two', THREE, [enter('2', 2), erase('2', 0, '2', 2), erase('4', 0, '4', 2), cut('1', 0, '1', 2), paste('0', 0)], { m: '//cc/', n: 'aa' }],
  ['its first word, put into a line of it that Enter moved down', THREE, [enter('2', 0), cut('1', 0, '1', 2), paste('3', 4)], { m: '//bbccaa/dd', n: 'aa' }],
  ['its first word, put into the second half of a line of it', THREE, [enter('2', 2), cut('1', 0, '1', 2), paste('3', 2)], { m: '/bb/ccaa/dd', n: 'aa' }],
  ['cut in two by Enter, the first line pasted nowhere', WORD, [enter('0', 6), cut('0', 0, '1', 0)], { x: 'les' }],
  ['cut in two by lines put in it, the second of them moved', OVER, [cut('3', 0, '4', 2), paste('1', 3), cut('2', 0, '3', 0), paste('0', 0)], { x: 'ceeffgg/dd/' }],
  ['its first paragraph, pasted nowhere', OVER, [cut('1', 0, '2', 0)], { x: 'dd/eeffgg/hh' }],
  ['its last paragraph, pasted nowhere', OVER, [cut('4', 0, '5', 0)], { x: 'cc/dd/eeffgg' }],
  ['its last paragraph, and lines put into the one before it', OVER, [cut('4', 0, '5', 0), copy('0', 0, '1', 2), paste('3', 3)], { x: 'cc/dd/eefaa/bbfgg' }],
  ['text beside it', WORD, [cut('0', 0, '0', 4), paste('2', 0)], { x: 'rules' }],
  ['what is before a page break in its paragraph', BROKEN, [cut('0', 0, '0', 3), paste('2', 0)], { x: 'two' }],
  ['what is behind that', BROKEN, [cut('1', 0, '1', 3), paste('2', 0)], { x: 'one' }],
  ['one that ends in a table in a cell', NESTED, [cut('1.0.0.0', 0, '1.0.0.0', 5), paste('2', 0)], { x: '/' }],
  ['one that ends there, dragged', NESTED, [drag('1.0.0.0', 0, '1.0.0.0', 5, '2', 0)], { x: '/' }],
  ['a copy', DOC, [copy('1', 0, '1', 8), paste('4', 0)], { x: 'Delivery' }],
  ['a copy of the section', DOC, [copy('1', 0, '2', 4), paste('4', 0)], { x: 'Delivery' }],
  ['a copy of cells', CELLS, [copy('1.0.0.0', 0, '1.0.1.0', 3), paste('1.1.0.0', 0)], { x: 'one', y: 'two' }],
  ['pasted nowhere', DOC, [cut('1', 0, '1', 8)], { x: '' }],
  ['the last word of a line, pasted nowhere', LAST, [cut('0', 4, '0', 9)], { x: '' }],
  ['the last word of a line, pasted nowhere, and another typed', LAST, [cut('0', 4, '0', 9), type('0', 4, 'laws')], { x: 'laws' }],
  ['the last word of a line, another pasted there', LAST, [copy('1', 0, '1', 5), paste('0', 4, '0', 9)], { x: '' }],
  // (as in the line of its own before: the bookmark of a text that is gone is around no other)
  ['pasted nowhere, its line joined to the one before', DOC, [cut('1', 0, '1', 8), back('1')], { x: '' }],
  ['another bookmarked word put into it, from a line behind it', TWO, [cut('2', 1, '2', 3), paste('1', 3)], { x: 'Delddivery', y: 'bb', z: 'dd' }],
  ['another bookmarked word put into it, from a line before it', TWO, [cut('0', 1, '0', 3), paste('1', 3)], { x: 'Delbbivery', y: 'bb', z: 'dd' }],
  ['it is moved, then two other bookmarked words are put into it', TWO, [cut('1', 0, '1', 8), paste('3', 0), cut('2', 1, '2', 3), paste('3', 3), cut('0', 1, '0', 3), paste('3', 7)], { x: 'Delddivbbery', y: 'bb', z: 'dd' }],
  ['pasted into another line and deleted there', DOC, [cut('1', 0, '1', 8), paste('3', 4), erase('3', 4, '3', 12)], { x: '' }],
  ['the cut undone before the paste', DOC, [cut('1', 0, '1', 8), undo, paste('4', 0)], { x: 'Delivery' }],
  ['text typed where it was', DOC, [cut('1', 0, '1', 8), type('1', 0, 'Shipping'), paste('4', 0)], { x: 'Shipping' }],
]
const ONCE: Case[] = [
  ['pasted twice', DOC, [cut('1', 0, '1', 8), paste('4', 0), paste('3', 0)], { x: 'Delivery' }],
  ['a section pasted twice', DOC, [cut('1', 0, '2', 4), paste('3', 0), paste('0', 0)], { x: 'Delivery' }],
  ['with its end, pasted twice', DOC, [cut('1', 0, '3', 0), paste('2', 0), paste('0', 0)], { x: 'Delivery' }],
  ['with its end, pasted into a cell and again', DOC + table([p(r('one')), p('')]) + p(''), [cut('1', 0, '3', 0), paste('3.0.1.0', 0), paste('2', 0)], { x: 'Delivery' }],
  ['the first paste undone', DOC, [cut('1', 0, '1', 8), paste('4', 0), undo, paste('3', 9)], { x: 'Delivery' }],
  ['cut again where it was pasted', DOC, [cut('1', 0, '1', 8), paste('4', 0), cut('4', 0, '4', 8), paste('0', 5)], { x: 'Delivery' }],
  ['half of what was pasted cut', DOC, [cut('1', 0, '1', 8), paste('4', 0), cut('4', 0, '4', 3), paste('0', 5)], { x: 'ivery' }],
  ['Enter in what was pasted', DOC, [cut('1', 0, '1', 8), paste('3', 4), enter('3', 7)], { x: 'Del/ivery' }],
  ['cells pasted twice', CELLS, [cut('1.0.0.0', 0, '1.0.1.0', 3), paste('1.1.0.0', 0), paste('1.0.0.0', 0)], { x: 'one', y: 'two' }],
]
/** paragraphs of another look, and one with a bookmark: ab[cd]ef */
const INTO = p(r('Title'), 'Heading1') + p(r('text')) + p(r('ab') + S() + r('cd', BOLD) + E() + r('ef')) + table([p(r('one')), p(r('two'))]) + p(r('end'))
const PARTED: Case[] = [
  ['before the bookmark', INTO, [copy('0', 0, '1', 4), paste('2', 1)], { x: 'cd' }],
  ['right before it', INTO, [copy('0', 0, '1', 4), paste('2', 2)], { x: 'cd' }],
  ['into it', INTO, [copy('0', 0, '1', 4), paste('2', 3)], { x: 'cTitle/textd' }],
  ['behind it', INTO, [copy('0', 0, '1', 4), paste('2', 5)], { x: 'cd' }],
  ['over some of its text', INTO, [copy('0', 0, '1', 4), paste('2', 1, '2', 3)], { x: 'd' }],
  ['a heading and a table before it', INTO, [copy('0', 0, '4', 3), paste('2', 1)], { x: 'cd' }],
  ['suggested', INTO, [copy('0', 0, '1', 4), track(true), paste('2', 1)], { x: 'cd' }],
  ['cut, with a bookmark of their own', p(S('a', 1) + r('Title') + E(1), 'Heading1') + p(r('text')) + p(r('ab') + S('b', 2) + r('cd', BOLD) + E(2) + r('ef')), [cut('0', 0, '1', 4), paste('1', 3)], { a: 'Title', b: 'cTitle/textd' }],
]
/** paragraphs deleted whole, one of them with an end of a bookmark that goes on outside: what is left of its text keeps it */
const ENDS = p(S() + r('aa')) + p(r('bb')) + p(r('cc') + E()) + p(r('dd')) + p(r('ee'))
const BEGINS = p(r('aa')) + p(r('bb')) + p(S() + r('cc')) + p(r('dd')) + p(r('ee') + E())
const DELETED: Case[] = [
  ['two, the second with its end', ENDS, [erase('1', 0, '3', 0)], { x: 'aa/' }],
  ['and some of the text before them', ENDS, [erase('0', 1, '3', 0)], { x: 'a' }],
  ['and some of the text after them', ENDS, [erase('1', 0, '3', 1)], { x: 'aa/' }],
  ['and other text typed', ENDS, [erase('1', 0, '3', 0), type('1', 0, 'X')], { x: 'aa/' }],
  ['two, the second with its start', BEGINS, [erase('1', 0, '3', 0)], { x: 'dd/ee' }],
  ['and some of the text before those', BEGINS, [erase('0', 1, '3', 0)], { x: '/ee' }],
  ['and some of the text after those', BEGINS, [erase('1', 0, '3', 1)], { x: 'd/ee' }],
  ['all of it', p(r('a')) + p(S() + r('b')) + p(r('c') + E()) + p(r('d')), [erase('0', 1, '3', 0)], {}],
  // (the paragraph of the file it was in is there still, with other text)
  ['one put into another line, and then that line', p(r('a')) + p(S() + r('one') + E()) + p(r('two')) + p(r('bc')) + p('') + p(r('de')), [cut('1', 0, '1', 3), paste('4', 0), cut('2', 0, '2', 3), paste('1', 0), erase('3', 1, '5', 1)], {}],
]

describe.each([
  ['text that is cut', GOES],
  ['a bookmark with text left', STAYS],
  ['a bookmark is there once', ONCE],
  ['paragraphs put into one with a bookmark', PARTED],
  ['paragraphs deleted', DELETED],
])('%s', (_, cases) => {
  test.each(cases)('%s', async (_, body, acts, want) => {
    const d = await load(await bareDocx(body))
    const was = await d.marks()
    for (const act of acts) {
      act(d)
      await d.settle()
    }
    const now = await d.marks()
    expect(now).toEqual(want)
    expect(await (await load(await d.file())).marks()).toEqual(now)
    let steps = 0
    for (; d.ed.canUndo; steps++) d.ed.undo()
    expect(await d.marks()).toEqual(was)
    while (steps--) d.ed.redo()
    expect(await d.marks()).toEqual(now)
  })
})

// (some programs give every bookmark the same id: an end is that of the start before it)
test.each<[name: string, acts: Act[], want: string]>([
  ['a letter typed in their line', [type('2', 7, '!')], '[x:one]/[y:two]/[x2:end] and! [y2:end]/'],
  ['two lines joined', [back('1')], '[x:one][y:two]/[x2:end] and [y2:end]/'],
  ['the text of one put behind another', [cut('0', 0, '0', 3), paste('1', 3)], '/[y:two][x:one]/[x2:end] and [y2:end]/'],
  ['before another', [cut('0', 0, '0', 3), paste('1', 0)], '/[x:one][y:two]/[x2:end] and [y2:end]/'],
  ['behind another in a line with more', [cut('0', 0, '1', 0), paste('0', 3), cut('0', 3, '0', 6), paste('0', 0)], '[x:one][y:two]//[x2:end] and [y2:end]/'],
])('bookmarks of one id, %s: each is around its own', async (_, acts, want) => {
  const d = await load(await bareDocx(p(S('x', 0) + r('one') + E(0)) + p(S('y', 0) + r('two') + E(0)) + p(S('x2', 0) + r('end') + E(0) + r(' and ') + S('y2', 0) + r('end') + E(0))))
  for (const act of acts) {
    act(d)
    await d.settle()
  }
  expect(said(await d.xml())).toBe(want)
})

test('twenty thousand bookmarks in one line that is cut and pasted: no longer than it has to take', async () => {
  const d = await load(await bareDocx(p(Array.from({ length: 20000 }, (_, i) => S(`m${i}`, i) + r('ab') + E(i)).join('')) + p('')))
  const from = performance.now()
  for (const act of [cut('0', 0, '0', 40000), paste('1', 0)]) {
    act(d)
    await d.settle()
  }
  // (each mark compared with all others took 5 to 15 s)
  expect(performance.now() - from).toBeLessThan(3000)
  expect((await d.xml()).match(/<w:bookmarkStart /g)).toHaveLength(20000)
})

describe('while changes are tracked', () => {
  const all = (accept: boolean): Act => (d) => void d.ed.reviewAll(accept)
  const ins = (inner: string) => `<w:ins w:id="${90 + inner.length}" w:author="Ann" w:date="2026-01-01T00:00:00Z">${inner}</w:ins>`
  test.each<Case>([
    ['cut and pasted: with the text that is still there, struck out', DOC, [track(true), cut('1', 0, '1', 8), paste('4', 0)], { x: 'Delivery' }],
    ['rejected, the file is as it was', DOC, [track(true), cut('1', 0, '1', 8), paste('4', 0), all(false)], { x: 'Delivery' }],
    ['a section, rejected', DOC, [track(true), cut('1', 0, '3', 0), paste('4', 0), all(false)], { x: 'Delivery' }],
    ['tracked from the paste on: it was cut for good', WORD, [cut('0', 4, '0', 9), track(true), paste('1', 6)], { x: 'rules' }],
    ['that one accepted', WORD, [cut('0', 4, '0', 9), track(true), paste('1', 6), all(true)], { x: 'rules' }],
    ['that one rejected: around no other text', WORD, [cut('0', 4, '0', 9), track(true), paste('1', 6), all(false)], { x: '' }],
    // (what the moved text has is said by its place among the marks of the file, and one of these is gone)
    ['moved after another bookmark beside it was rejected', p(r('see ') + ins(S('y', 2) + E(2)) + S() + r('rules', BOLD) + E() + r(' now')) + p(r('hello world')), [all(false), cut('0', 4, '0', 9), paste('1', 6)], { x: 'rules' }],
    ['cells, tracked from the paste on', CELLS, [cut('1.0.0.0', 0, '1.0.1.0', 3), track(true), paste('1.1.0.0', 0)], { x: 'one', y: 'two' }],
  ])('%s', async (_, body, acts, want) => {
    const d = await load(await bareDocx(body))
    for (const act of acts) {
      act(d)
      await d.settle()
    }
    expect(await d.marks()).toEqual(want)
  })
})

describe('other marks beside the text', () => {
  const [FROM, TO] = ['<w:permStart w:id="7" w:ed="Ann"/>', '<w:permEnd w:id="7"/>']
  const allowed = (inner: string) => FROM + inner + TO
  const SAID = p(r('see ') + allowed(r('rules', BOLD)) + r(' now')) + p(r('hello world')) + p('')
  /** from the second paragraph to the fifth, as in OVER */
  const LINES = OVER.replace(S(), FROM).replace(E(), TO)
  test.each<Case>([
    ['cut and pasted into another line', SAID, [cut('0', 4, '0', 9), paste('1', 6)], { Ann: 'rules' }],
    ['the heading it is on', p(allowed(r('Delivery')), 'Heading1') + p(r('Body')) + p(''), [cut('0', 0, '1', 4), paste('1', 0)], { Ann: 'Delivery' }],
    ['half of it cut', SAID, [cut('0', 6, '0', 9), paste('2', 0)], { Ann: 'ru' }],
    ['a copy', SAID, [copy('0', 4, '0', 9), paste('2', 0)], { Ann: 'rules' }],
    ['paragraphs put in before it', SAID, [copy('1', 0, '2', 0), paste('0', 2)], { Ann: 'rules' }],
    ['Enter before it', SAID, [enter('0', 2)], { Ann: 'rules' }],
    ['Enter in it', SAID, [enter('0', 6)], { Ann: 'ru/les' }],
    ['a copy put in right behind it', SAID, [copy('1', 0, '1', 5), paste('0', 9)], { Ann: 'ruleshello' }],
    ['a copy put in right behind its second half', SAID, [enter('0', 6), copy('2', 0, '2', 5), paste('1', 3)], { Ann: 'ru/leshello' }],
    ['the last word of a line replaced by a copy', p(r('see ') + allowed(r('rules', BOLD))) + p(r('hello')), [copy('1', 0, '1', 5), paste('0', 4, '0', 9)], { Ann: 'hello' }],
    ['the first of its paragraphs moved', LINES, [cut('1', 0, '2', 0), paste('0', 0)], { Ann: 'dd/eeffgg/hh' }],
    ['the last of its paragraphs moved', LINES, [cut('4', 0, '5', 0), paste('5', 0)], { Ann: 'cc/dd/eeffgg' }],
    ['the last two of its paragraphs deleted', LINES, [erase('3', 0, '5', 0)], { Ann: 'cc/dd/' }],
    ['all of its paragraphs moved', LINES, [cut('1', 0, '5', 0), paste('0', 0)], { Ann: 'cc/dd/eeffgg/hh' }],
  ])('what a person may edit: %s', async (_, body, acts, want) => {
    const d = await load(await bareDocx(body))
    for (const act of acts) {
      act(d)
      await d.settle()
    }
    expect(marks(await d.xml(), 'perm')).toEqual(want)
    while (d.ed.canUndo) d.ed.undo()
    expect(await d.xml()).toContain(body)
  })

  const COMMENT: DocxParts = {
    files: { 'word/comments.xml': wordPart('comments', '<w:comment w:id="0" w:author="Ann"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment>') },
    rels: '<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>',
    types: '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>',
  }
  const NOTE = '<w:commentRangeStart w:id="0"/><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>'
  const withNote = (...at: [string, string]) => p(r('Intro')) + p(at[0] && r(at[0]), 'Heading1').replace('</w:p>', `${NOTE}${at[1] && r(at[1], BOLD)}</w:p>`) + p(r('See above')) + p('')
  const shown = (xml: string) => xml.replace(/^.*<w:body>/s, '').replace(/<w:commentReference[^>]*>/g, '#').replace(/<\/w:p>/g, '/').replace(/<[^>]*>/g, '')
  test.each<[name: string, body: string, acts: Act[], want: string]>([
    ['before the text', withNote('', 'Delivery'), [cut('1', 0, '1', 8), paste('3', 0)], 'Intro//See above/#Delivery/'],
    ['behind it', withNote('Delivery', ''), [cut('1', 0, '1', 8), paste('3', 0)], 'Intro//See above/Delivery#/'],
    ['in it', withNote('Deli', 'very'), [cut('1', 0, '1', 8), paste('2', 4)], 'Intro//See Deli#veryabove//'],
    ['with the text before it cut', withNote('Deli', 'very'), [cut('1', 0, '1', 4), paste('3', 0)], 'Intro/#very/See above/Deli/'],
    ['a copy', withNote('', 'Delivery'), [copy('1', 0, '1', 8), paste('3', 0)], 'Intro/#Delivery/See above/Delivery/'],
  ])('a comment on no text, %s', async (_, body, acts, want) => {
    const d = await load(await bareDocx(body, COMMENT))
    for (const act of acts) {
      act(d)
      await d.settle()
    }
    expect(shown(await d.xml())).toBe(want)
    while (d.ed.canUndo) d.ed.undo()
    expect(await d.xml()).toContain(body)
  })
})

async function room(body: string, people: number) {
  const src = await bareDocx(body)
  const hub = new CollabHub()
  const all: (Doc & { collab: ReturnType<typeof startCollab> })[] = []
  for (let i = 0; i < people; i++) {
    const d = await load(src)
    registerHost(d.client, 'docx', { editor: d.ed, st: d.st })
    all.push({ ...d, collab: startCollab(d.client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name: `P${i}` } }) })
  }
  const same = async () => {
    for (let i = 0; i < 3000; i++) {
      await Bun.sleep(1)
      await Promise.all(all.map((d) => d.collab.session.idle()))
      if (all.every((d) => d.collab.pending === 0 && d.collab.status === 'live' && !d.ed.busy && d.collab.session.rev === all[0].collab.session.rev)) return
    }
    throw new Error('the copies did not meet')
  }
  await same()
  /** the ranges, which all copies save alike */
  const saved = async () => {
    await same()
    const [one, ...others] = await Promise.all(all.map((d) => d.xml()))
    for (const x of others) expect(x).toBe(one)
    return marks(one)
  }
  return { all, same, saved, end: () => all.forEach((d) => d.collab.close()) }
}

describe('two people at once', () => {
  const MOVED = [cut('1', 0, '1', 8), paste('4', 0)]
  const INTO_LINE = [cut('1', 0, '1', 8), paste('3', 4)]
  test.each<[name: string, body: string, one: Act[], two: Act[], want: Record<string, string>]>([
    ['a heading moved, the other does nothing', DOC, MOVED, [], { x: 'Delivery' }],
    ['a heading moved, typed in by the other', DOC, MOVED, [type('1', 3, 'Q')], { x: 'Delivery' }],
    ['a heading moved, Enter in it', DOC, MOVED, [enter('1', 3)], { x: 'Delivery' }],
    ['a heading moved, its line deleted', DOC, MOVED, [erase('1', 0, '2', 0)], { x: 'Delivery' }],
    ['a heading moved, half of it moved by the other', DOC, MOVED, [cut('1', 0, '1', 4), paste('3', 0)], { x: 'Delivery' }],
    ['moved by both', DOC, MOVED, [cut('1', 0, '1', 8), paste('3', 0)], { x: 'Delivery' }],
    ['moved by both with its line', DOC, [cut('1', 0, '3', 0), paste('2', 0)], [cut('1', 0, '3', 0), paste('0', 0)], { x: 'Delivery' }],
    ['moved into a line, typed there by the other', DOC, INTO_LINE, [type('3', 4, 'Q')], { x: 'Delivery' }],
    ['moved into a line, Enter before the place', DOC, INTO_LINE, [enter('3', 2)], { x: 'Delivery' }],
    ['moved into a line, Enter behind the place', DOC, INTO_LINE, [enter('3', 6)], { x: 'Delivery' }],
    ['a word moved, Enter in its sentence', WORD, [cut('0', 4, '0', 9), paste('1', 6)], [enter('0', 2)], { x: 'rules' }],
    ['a word moved, its sentence deleted', WORD, [cut('0', 4, '0', 9), paste('1', 6)], [erase('0', 0, '1', 0)], { x: 'rules' }],
  ])('%s', async (_, body, one, two, want) => {
    for (const first of [0, 1]) {
      const { all, saved, end } = await room(body, 2)
      for (const who of [first, 1 - first]) for (const act of who ? two : one) act(all[who])
      expect(await saved()).toEqual(want)
      end()
    }
  })

  // (the cut gives the line beside it an end of the bookmark, or takes the bookmark from a line: that is all it does there)
  const LAST_LINE = [cut('4', 0, '5', 0)]
  const FIRST_LINE = [cut('1', 0, '2', 0)]
  const WORD_OUT = [cut('1.0.0.0', 0, '1.0.0.0', 3), paste('2', 0)]
  /** a line of two bookmarks, the second of which goes on in the next */
  const PAIR = p(r('zero')) + p(r('one')) + p(S('m', 1) + r('two') + E(1) + S('n', 2) + r('2', BOLD)) + p(r('three') + E(2)) + p(r('four'))
  const LINE_BEFORE = [cut('1', 0, '2', 0), paste('1', 0)]
  const LINE_AFTER = [cut('3', 0, '4', 0)]
  /** the lines of the text: in capitals what is bold, `=` before one in the middle */
  const lines = (xml: string) =>
    [...xml.matchAll(/<w:p>(.*?)<\/w:p>/g)].map(([, p]) => (p.includes('<w:jc w:val="center"/>') ? '=' : '') + p.replace(/<w:r>.*?<\/w:r>/g, (r) => (r.includes('<w:b/>') ? r.toUpperCase() : r)).replace(/<[^>]*>/g, '')).join('/')
  test.each<[name: string, body: string, one: Act[], two: Act[], text: string, want: Record<string, string>]>([
    ['the last line of a bookmark cut, typed in the one before it', OVER, LAST_LINE, [type('3', 2, 'Q')], 'aa/bbcc/dd/eeQffgg/jj/kk', { x: 'cc/dd/eeQffgg' }],
    ['the last line of a bookmark cut, Enter in the one before it', OVER, LAST_LINE, [enter('3', 2)], 'aa/bbcc/dd/ee/ffgg/jj/kk', { x: 'cc/dd/ee/ffgg' }],
    ['the last line of a bookmark cut, the one before it joined to another', OVER, LAST_LINE, [back('3')], 'aa/bbcc/ddeeffgg/jj/kk', { x: 'cc/ddeeffgg' }],
    ['the last line of a bookmark cut, the one before it made bold', OVER, LAST_LINE, [bold('3', 0, '3', 6)], 'aa/bbcc/dd/EEFFGG/jj/kk', { x: 'cc/dd/eeffgg' }],
    ['the last line of a bookmark cut, the one before it put in the middle', OVER, LAST_LINE, [centred('3')], 'aa/bbcc/dd/=eeffgg/jj/kk', { x: 'cc/dd/eeffgg' }],
    ['the first line of a bookmark cut, typed in the next', OVER, FIRST_LINE, [type('2', 1, 'Q')], 'aa/dQd/eeffgg/hhii/jj/kk', { x: 'dQd/eeffgg/hh' }],
    ['the first line of a bookmark cut, the next put in the middle', OVER, FIRST_LINE, [centred('2')], 'aa/=dd/eeffgg/hhii/jj/kk', { x: 'dd/eeffgg/hh' }],
    ['a heading moved, its line put in the middle', DOC, MOVED, [centred('1')], 'Intro/=/Body/See above/Delivery', { x: 'Delivery' }],
    ['a word moved, its sentence made bold', WORD, [cut('0', 4, '0', 9), paste('1', 6)], [bold('0', 0, '0', 13)], 'SEE  NOW/hello RULESworld/', { x: 'rules' }],
    ['a word moved in its sentence, Enter before it', WORD, [cut('0', 4, '0', 9), paste('0', 8)], [enter('0', 2)], 'se/e  nowRULES/hello world/', { x: 'rules' }],
    ['moved to an empty line, that line joined to the one before', DOC, MOVED, [back('4')], 'Intro//Body/See aboveDelivery', { x: 'Delivery' }],
    ['a word moved out of a cell, the table made bold', CELLS, WORD_OUT, [bold('1.0.0.0', 0, '1.1.1.0', 0)], 'Intro//TWO///one', { x: 'one', y: 'two' }],
    ['a word moved out of a cell, its row deleted', CELLS, WORD_OUT, [(d) => (at(d, '1.0.0.0', 0), void d.ed.tableOp('delRow'))], 'Intro///one', { x: 'one' }],
    ['a line put right before one with bookmarks, typed in that', PAIR, LINE_BEFORE, [type('2', 1, 'Q')], 'zero/one/tQwo2/three/four', { m: 'tQwo', n: '2/three' }],
    ['a line put right before one with bookmarks, the next one cut', PAIR, LINE_BEFORE, LINE_AFTER, 'zero/one/two2/four', { m: 'two', n: '2' }],
    ['Enter before a line with bookmarks, the next one cut', PAIR, [enter('2', 0)], LINE_AFTER, 'zero/one//two2/four', { m: 'two', n: '2' }],
    ['its end put before the rest of it, with lines, and that rest deleted', p(r('ab')) + p(S() + r('cdef') + E() + r('ghijk', BOLD)) + p(r('lm')) + p(r('end')), [cut('1', 3, '2', 2), paste('1', 0)], [erase('0', 1, '1', 7)], 'afGHIJK/lm/end', { x: 'f' }],
  ])('%s: nothing of the other is lost', async (_, body, one, two, text, want) => {
    for (const first of [0, 1]) {
      const { all, saved, end } = await room(body, 2)
      for (const who of [first, 1 - first]) for (const act of who ? two : one) act(all[who])
      expect(await saved()).toEqual(want)
      expect(lines(await all[0].xml())).toBe(text)
      end()
    }
  })

  // (the text of the two lines is one run then in the copy that joined them, and two in the other)
  test.each<[name: string, before: Act[], lines: string[], text: string]>([
    ['the heading deleted', [erase('1', 0, '2', 0)], ['2', '1'], 'Intro/[x:]twoBody/See above//'],
    ['the heading deleted, the line behind it joined to the one before', [erase('1', 0, '2', 0), back('1')], ['1', '0'], 'twoIntroBody[x:]/See above//'],
  ])('a line joined to one of another program, whose text the other deletes: %s', async (_, before, [line, above], text) => {
    for (const first of [0, 1]) {
      const { all, same, saved, end } = await room(DOC, 2)
      for (const act of before) (act(all[0]), await same())
      all[0].clip.setData('text/html', '<h1>one</h1><p>two</p>')
      paste(above, 0)(all[0])
      await same()
      for (const who of [first, 1 - first]) (who ? erase(above, 0, above, 3) : back(line))(all[who])
      expect(await saved()).toEqual({ x: '' })
      expect(said(await all[0].xml())).toBe(text)
      end()
    }
  })

  test('what the other did in the line beside a cut can still be taken back', async () => {
    const { all, same, saved, end } = await room(OVER, 2)
    enter('3', 2)(all[1])
    await same()
    cut('5', 0, '6', 0)(all[0])
    expect(await saved()).toEqual({ x: 'cc/dd/ee/ffgg' })
    all[1].ed.undo()
    expect(await saved()).toEqual({ x: 'cc/dd/eeffgg' })
    expect(lines(await all[1].xml())).toBe('aa/bbcc/dd/eeffgg/jj/kk')
    end()
  })

  test.each<[name: string, body: string, one: Act[], two: Act[], back: Record<string, string>, again: Record<string, string>]>([
    ['typed in the line it was in', DOC, MOVED, [type('1', 0, 'New')], { x: 'NewDelivery' }, { x: 'Delivery' }],
    ['typed in the moved text, which stays then', DOC, MOVED, [type('4', 3, 'Q')], { x: 'Delivery' }, { x: 'DelQivery' }],
    ['typed in the sentence a word was in', WORD, [cut('0', 4, '0', 9), paste('1', 6)], [type('0', 2, 'Q')], { x: 'rules' }, { x: 'rules' }],
    ['typed beside the moved word', WORD, [cut('0', 4, '0', 9), paste('1', 6)], [type('1', 2, 'Q')], { x: 'rules' }, { x: 'rules' }],
  ])('a move taken back and made again, after the other %s', async (_, body, one, two, back, again) => {
    const { all, same, saved, end } = await room(body, 2)
    for (const act of one) act(all[0])
    await same()
    for (const act of two) act(all[1])
    await same()
    for (const _ of one) (all[0].ed.undo(), await same())
    expect(await saved()).toEqual(back)
    for (const _ of one) (all[0].ed.redo(), await same())
    expect(await saved()).toEqual(again)
    end()
  })
})
