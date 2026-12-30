import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import type { DocxDocument } from '../src/core/docx/parser'
import { settled } from '../src/core/docx/writer'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { compact, startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import type { DocxOp } from '../src/collab/docx'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { plen, runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { OTHER, unbound } from './xml-names'

/**
 * The paragraphs and tables of a saved file stand in the editor's order, whatever was edited, undone and redone (#132),
 * and what the editor does not show (bookmarks between them, content controls, section breaks) stays where it was.
 */

const clients: DocumentClient[] = []
const rooms: Collab[] = []
afterEach(() => {
  for (const c of rooms.splice(0)) c.close()
  for (const c of clients.splice(0)) c.destroy()
})

async function editor(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  const doc = (client as unknown as { engine: { docx: DocxDocument } }).engine.docx
  return { client, st, ed: new DocxEditor(client, st, () => {}), doc }
}
type Open = Awaited<ReturnType<typeof editor>>

async function settle(ed: DocxEditor) {
  for (let i = 0; ed.busy && i < 2000; i++) await Bun.sleep(1)
  expect(ed.busy).toBe(false)
}

const words = (p: Block) => (p.t === 'p' ? runsText(p.runs as RRun[]) : '')
/** the blocks of the body: the text of a paragraph, `[text]` for a table (section breaks left out: part of their paragraph) */
const order = (blocks: Block[]): string[] => blocks.flatMap((b) => (b.t === 'p' ? [words(b)] : b.t === 'tbl' ? [`[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(words).join('/')).join('|')).join(';')}]`] : []))

async function reopened(saved: Blob): Promise<string[]> {
  const { client, st } = await editor(saved)
  const out = order(st.blocks)
  client.destroy()
  return out
}

const partOf = async (saved: Blob) => new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(saved))).bytes('word/document.xml'))

/** the body as saved, each table as its text alone (one brought back is written anew); `w:` for the prefixes `prefixed` gives */
async function body(saved: Blob): Promise<string> {
  const xml = (await partOf(saved)).replace(/ xmlns(:[wz])?="[^"]*"(?=[^<]*>)/g, '').replace(/(<\/?)(z:)?(?=\w+[ />])/g, '$1w:')
  return xml.replace(/^[^]*<w:body>/, '').replace(/<w:tbl>[^]*?<\/w:tbl>/g, (t) => `[${[...t.matchAll(/<w:t [^>]*>([^<]*)/g)].map((m) => m[1]).join('|')}]`)
}

const at = (a: number, o: number, b = a, p = o): Sel => ({ a: { pa: String(a), o }, f: { pa: String(b), o: p } })
const find = (x: Open, text: string) => order(x.st.blocks.filter((b) => b.t !== 'sect')).indexOf(text)
/** the caret goes into table `bi` (there is no page to have it) */
function inTable(x: Open, bi: number) {
  const pa = `${bi}.0.0.0`
  x.ed.input.sel = () => ({ a: { pa, o: 0 }, f: { pa, o: 0 } })
}
function deleteTable(x: Open, bi: number) {
  inTable(x, bi)
  x.ed.tableOp('delTable')
}
/** deletes from inside block `a` to inside block `b`, one letter of each left */
const deleteText = (x: Open, a: number, b: number) => opDelete(x.ed, at(a, 1, b, 1))
/** a table pasted at a caret */
function pasteTable(x: Open, bi: number, o: number, text: string) {
  const cell = { paras: [{ runs: [{ t: 'text', text, s: {} }] }], colSpan: 1, rowSpan: 1 }
  ;(x.ed as unknown as { pasteTable(sel: Sel, rows: unknown[][]): void }).pasteTable(at(bi, o), [[cell]])
}
const undo = (x: Open, n = 1) => { for (let i = 0; i < n; i++) x.ed.undo() }
const redo = (x: Open, n = 1) => { for (let i = 0; i < n; i++) x.ed.redo() }

/** the file saved now has the editor's order (returned), and its XML no name whose namespace is not declared */
async function check(x: Open): Promise<string[]> {
  await settle(x.ed)
  const now = order(x.st.blocks)
  const saved = await x.client.call('save')
  expect(await reopened(saved)).toEqual(now)
  expect(unbound(await partOf(saved))).toEqual([])
  return now
}

const start = (n: number) => `<w:bookmarkStart w:id="${n}" w:name="b${n}"/>`
const end = (n: number) => `<w:bookmarkEnd w:id="${n}"/>`
const mark = (n: number) => start(n) + end(n)
const control = (xml: string) => `<w:sdt><w:sdtPr><w:tag w:val="c"/></w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
/** `element` with what it holds under another prefix, or none, which it declares */
const prefixed = (element: string, z: 'z:' | '' = 'z:') => element.replace(/^(<[\w:]+)([^>]*>)([^]*)(<\/[\w:]+>)$/, (_, q, rest, xml: string, close) => `${q} xmlns${z ? ':z' : ''}="${W_NS}"${rest}${z ? xml.replaceAll('w:', 'z:') : xml.replace(/(<\/?)w:/g, '$1')}${close}`)
/** `element` with `z:` for `w:`, which is something else in it */
const otherW = (element: string) => element.replaceAll('w:', 'z:').replace(/^<[\w:]+/, `$& xmlns:z="${W_NS}" xmlns:w="${OTHER}"`)
/** content for a program that knows more, and what is read here: several blocks of one body item */
const alternate = (xml: string) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:zz="urn:x"><mc:Choice Requires="zz"><w:p/></mc:Choice><mc:Fallback>${xml}</mc:Fallback></mc:AlternateContent>`
const SECT = '<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'

describe('a table brought back by undo is saved where the editor has it (#132)', () => {
  test('text deleted across its place: undone, redone, undone again', async () => {
    const all = ['One', '[t]', 'Two', 'Three']
    const x = await editor(await bareDocx(para('One') + table([['t']]) + para('Two') + para('Three')))
    deleteTable(x, 1)
    deleteText(x, 0, 1)
    expect(await check(x)).toEqual(['Owo', 'Three'])
    for (let i = 0; i < 2; i++) {
      undo(x, 2)
      expect(await check(x)).toEqual(all)
      redo(x, 1)
      expect(await check(x)).toEqual(['One', 'Two', 'Three'])
      redo(x, 1)
      expect(await check(x)).toEqual(['Owo', 'Three'])
    }
    undo(x, 2)
    // (all at once, no answer of the worker waited for; saved twice)
    redo(x, 2)
    undo(x, 2)
    expect(await check(x)).toEqual(all)
    expect(await check(x)).toEqual(all)
  })

  test('tables next to each other, first and last in the document', async () => {
    const x = await editor(await bareDocx(table([['a']]) + table([['b']]) + para('One') + table([['c']]) + table([['d']]) + para('Two') + table([['e']])))
    const all = order(x.st.blocks)
    for (const bi of [6, 4, 3]) deleteTable(x, bi)
    deleteText(x, 2, 3)
    for (const bi of [1, 0]) deleteTable(x, bi)
    expect(await check(x)).toEqual(['Owo'])
    undo(x, 6)
    expect(await check(x)).toEqual(all)
  })

  test('tables with nothing but tables around them', async () => {
    const x = await editor(await bareDocx(['a', 'b', 'c'].map((t) => table([[t]])).join('')))
    deleteTable(x, 1)
    expect(await check(x)).toEqual(['[a]', '[c]'])
    deleteTable(x, 0)
    undo(x, 2)
    expect(await check(x)).toEqual(['[a]', '[b]', '[c]'])
    for (let i = 0; i < 3; i++) deleteTable(x, 0)
    expect(await check(x)).toEqual([])
    undo(x, 3)
    expect(await check(x)).toEqual(['[a]', '[b]', '[c]'])
  })

  test('one deletion over several tables', async () => {
    const x = await editor(await bareDocx(para('One') + table([['a']]) + para('Two') + table([['b']]) + table([['c']]) + para('Three') + para('Four')))
    const all = order(x.st.blocks)
    x.ed.deleteAcross({ pa: '0', o: 1 }, { pa: '5', o: 1 })
    deleteText(x, 0, 1)
    expect(await check(x)).toEqual(['Oour'])
    undo(x, 2)
    expect(await check(x)).toEqual(all)
    redo(x, 1)
    expect(await check(x)).toEqual(['Ohree', 'Four'])
    undo(x, 1)
    expect(await check(x)).toEqual(all)
  })

  test('deleted, saved, then brought back; and edited after', async () => {
    const x = await editor(await bareDocx(para('One') + table([['t']]) + para('Two')))
    deleteTable(x, 1)
    expect(await check(x)).toEqual(['One', 'Two'])
    deleteText(x, 0, 1)
    expect(await check(x)).toEqual(['Owo'])
    undo(x, 2)
    expect(await check(x)).toEqual(['One', '[t]', 'Two'])
    inTable(x, 1)
    x.ed.tableOp('rowBelow')
    opEnter(x.ed, at(2, 1))
    opEnter(x.ed, at(0, 1))
    expect(await check(x)).toEqual(['O', 'ne', '[t;]', 'T', 'wo'])
    undo(x, 3)
    expect(await check(x)).toEqual(['One', '[t]', 'Two'])
  })
})

test('a table pasted beside or between tables of the file is saved there', async () => {
  const x = await editor(await bareDocx(para('One') + table([['a']]) + para('Two') + table([['b']]) + para('Three')))
  pasteTable(x, 2, 0, 'v')
  expect(await check(x)).toEqual(['One', '[a]', '[v]', 'Two', '[b]', 'Three'])
  pasteTable(x, 5, 0, 'w')
  deleteTable(x, 4)
  deleteTable(x, 1)
  expect(await check(x)).toEqual(['One', '[v]', 'Two', '[w]', 'Three'])
  undo(x, 2)
  expect(await check(x)).toEqual(['One', '[a]', '[v]', 'Two', '[b]', '[w]', 'Three'])
})

test('a paragraph put between two tables of the file is saved there', async () => {
  const x = await editor(await bareDocx(para('One') + table([['a']]) + para('Two') + table([['b']]) + para('Three')))
  // (what a collaborator's edit does: the paragraph taken out with no other in the range, and put back)
  const [two] = x.st.blocks.slice(2, 3)
  x.ed.replaceBlocks(2, 1, [], null, false)
  expect(await check(x)).toEqual(['One', '[a]', '[b]', 'Three'])
  x.ed.replaceBlocks(2, 0, [two, { ...(two as Paragraph), pid: x.ed.nextPid++, from: (two as Paragraph).pid, orig: [], edited: true }], null, false)
  expect(await check(x)).toEqual(['One', '[a]', 'Two', 'Two', '[b]', 'Three'])
})

test('what the editor does not show stays where it was: bookmarks, content controls, section breaks', async () => {
  const x = await editor(await bareDocx(`${para('One')}${mark(1)}${table([['a']])}\n${mark(2)}${para('Two', SECT)}${control(para('Three') + para('Four'))}${mark(3)}${table([['b']])}${mark(4)}${para('Five')}`))
  const was = await body(await x.client.call('save'))
  deleteTable(x, find(x, '[a]'))
  deleteText(x, 0, 1)
  // (the section break of "Two" is a block of its own in the editor)
  expect(x.st.blocks[1].t).toBe('sect')
  deleteText(x, 2, 3)
  deleteTable(x, 3)
  deleteText(x, 2, 3)
  await settle(x.ed)
  expect(order(x.st.blocks)).toEqual(['Owo', 'Tive'])
  undo(x, 5)
  await check(x)
  expect(await body(await x.client.call('save'))).toBe(was)
})

test('a table pasted after a table that shares its content control with text goes after that table', async () => {
  const x = await editor(await bareDocx(para('One') + control(para('P') + table([['a']]) + para('Q')) + control(para('R') + table([['b']])) + para('Two')))
  pasteTable(x, 3, 0, 'v')
  pasteTable(x, 7, 0, 'w')
  expect(await check(x)).toEqual(['One', 'P', '[a]', '[v]', 'Q', 'R', '[b]', '[w]', 'Two'])
})

/** a body as saved, in short: a paragraph as its text (`§`: it ends a section), a table as `[text]`, `( )` a content control, `{ }` a bookmark */
const short = (xml: string) =>
  (xml.match(/\[[^\]]*\]|<w:p>[^]*?<\/w:p>|<w:bookmark(?:Start|End) |<\/?w:sdt>/g) ?? [])
    .map((t) => (t.startsWith('<w:p>') ? t.replace(/<[^>]*>/g, '') + (t.includes('<w:sectPr') ? '§' : '') : ({ '<w:sdt>': '(', '</w:sdt>': ')', '<w:bookmarkStart ': '{', '<w:bookmarkEnd ': '}' }[t] ?? t)))
    .join(' ')

describe('new and restored blocks beside what the editor does not show', () => {
  test.each<[string, string, (x: Open) => void, string]>([
    ['the last table, after a control with text and a table, back by undo', control(para('M') + table([['a']])) + table([['b']]), (x) => (deleteTable(x, 2), undo(x)), '( M [a] ) [b]'],
    ['a table pasted after a control with several tables', para('One') + control(table([['a']]) + para('M') + table([['b']])) + para('Two'), (x) => pasteTable(x, 4, 0, 'v'), 'One ( [a] M [b] ) [v] Two'],
    ['a table pasted after a bookmark around a table', para('One') + start(1) + table([['a']]) + end(1) + para('Two'), (x) => pasteTable(x, 2, 0, 'v'), 'One { [a] } [v] Two'],
    ['a table pasted after a control that ends a section', control(para('One', SECT)) + para('Two'), (x) => pasteTable(x, 2, 0, 'v'), '( One§ ) [v] Two'],
    ['a table put between a paragraph and the section break after it, in a control', control(para('One', SECT)) + para('Two'), (x) => ((x.ed.input.sel = () => at(0, 0)), x.ed.insertTable(1, 1)), '( One [] § ) Two'],
    ['text left in a bookmark whose paragraph is joined to the one before', para('One') + start(1) + para('Two') + end(1) + para('Three'), (x) => (pasteTable(x, 1, 1, 'v'), x.ed.deleteAcross({ pa: '0', o: 1 }, { pa: '1', o: 1 })), 'O { [v] wo } Three'],
    ['a table brought back in front of text brought back before it', para('One', SECT) + para('Two', SECT) + table([['a']]) + table([['b']]) + para('Three', SECT) + para('End'), (x) => (deleteText(x, 0, 2), x.ed.deleteAcross({ pa: '0', o: 1 }, { pa: String(find(x, 'Three') + 2), o: 1 }), undo(x, 2)), 'One§ Two§ [a] [b] Three§ End'],
    ['a table pasted between the blocks of an mc:AlternateContent', para('First') + alternate(table([['a']]) + para('M', SECT)) + para('Last'), (x) => pasteTable(x, 2, 0, 'v'), 'First [a] [v] M§ Last'],
    ['the same, with a table on both sides', para('First') + alternate(table([['a']]) + para('M', SECT) + table([['b']])) + para('Last'), (x) => (pasteTable(x, 2, 0, 'v'), pasteTable(x, find(x, 'Last') + 1, 0, 'w')), 'First [a] [v] M§ [b] [w] Last'],
  ])('%s', async (_, xml, edit, want) => {
    const x = await editor(await bareDocx(xml))
    edit(x)
    await check(x)
    expect(short(await body(await x.client.call('save')))).toBe(want)
  })
})

/** the paragraph or table of the saved body that holds `text`, as written */
const holding = (xml: string, text: string) => [...xml.matchAll(/<((?:\w+:)?(?:p|tbl))[ >](?:(?!<\/\1>)[^])*<\/\1>/g)].map((m) => m[0]).find((t) => t.includes(text)) ?? ''

describe('what is written elsewhere than the file has it has the namespaces it uses', () => {
  const run = (text: string, rPr = '') => `<w:r>${rPr}<w:t>${text}</w:t></w:r>`
  const FULL = `<w:p>${start(5)}${run('Ab', '<w:rPr><w:b/></w:rPr>')}${end(5)}<w:hyperlink w:anchor="b5" w:tooltip="q">${run('link')}</w:hyperlink><w:sdt><w:sdtPr><w:tag w:val="in"/></w:sdtPr><w:sdtContent>${run('held')}</w:sdtContent></w:sdt><w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r><w:r><w:object/></w:r>${run('end')}</w:p>`
  /** the paragraph of the control joined to the one before it, or that one's text put in the control */
  const saved = async (x: Open) => (await check(x), partOf(await x.client.call('save')))

  test.each<['z:' | '']>([['z:'], ['']])('the runs, links, marks and controls of a paragraph joined to one before its control (`%s`)', async (z) => {
    const x = await editor(await bareDocx(para('One') + prefixed(control(FULL + para('Two')), z) + para('End')))
    x.ed.deleteAcross({ pa: '0', o: 2 }, { pa: '1', o: 1 })
    const xml = holding(await saved(x), 'held')
    expect(xml.startsWith('<w:p>')).toBe(true)
    expect(xml).toContain(`<${z}bookmarkStart xmlns${z ? ':z' : ''}="${W_NS}"`)
    expect(xml.match(/\btag |bookmark(Start|End) |<(z:)?object|<(z:)?b[ /]/g)).toHaveLength(5)
    if (z) expect(xml).toMatch(/<z:hyperlink xmlns:z="[^"]*" z:anchor="b5" z:tooltip="q">.*<\/z:hyperlink>/)
    undo(x)
    expect(await saved(x)).not.toContain(z ? '<z:p xmlns' : '<p xmlns')
  })

  test('text of the body put in a control, paragraphs split and tables pasted there: nothing is declared again', async () => {
    const x = await editor(await bareDocx(prefixed(control(para('Four') + FULL)) + para('One') + para('End')))
    opEnter(x.ed, at(0, 2))
    x.ed.deleteAcross({ pa: '2', o: 1 }, { pa: '3', o: 1 })
    pasteTable(x, 1, 1, 'v')
    expect((await saved(x)).match(/xmlns:z=/g)).toHaveLength(1)
  })

  test('a new table in a control that declares `w` as something else', async () => {
    const other = prefixed(control(para('Four') + para('Five'))).replace('xmlns:z', 'xmlns:w="urn:x" xmlns:z').replace('<w:sdt ', '<z:sdt ').replace('</w:sdt>', '</z:sdt>')
    const x = await editor(await bareDocx(para('One') + other + para('End')))
    pasteTable(x, 2, 0, 'v')
    expect(await saved(x)).toContain(`<w:tbl xmlns:w="${W_NS}">`)
  })

  test('what is written with the prefix of its new place, from one where that prefix is something else', async () => {
    const src = `<z:p xmlns:z="${W_NS}" xmlns:w="urn:other"><z:r><z:rPr><z:b/><z:lang z:val="de" w:x="1"/></z:rPr><z:t>Two</z:t></z:r><z:hyperlink z:anchor="b" w:x="1"><z:r><z:t>link</z:t></z:r></z:hyperlink><z:sdt><z:sdtPr><w:x/></z:sdtPr><z:sdtContent><z:r><z:t>held</z:t></z:r></z:sdtContent></z:sdt></z:p>`
    const x = await editor(await bareDocx(para('One').replace('<w:p>', `<w:p xmlns:z="${W_NS}">`) + src))
    x.ed.deleteAcross({ pa: '0', o: 2 }, { pa: '1', o: 1 })
    const xml = holding(await saved(x), 'held')
    expect(xml).toContain('<w:rPr><z:b/><z:lang xmlns:w="urn:other" z:val="de" w:x="1"/></w:rPr>')
    expect(xml).toMatch(/<z:hyperlink xmlns:(\w+)="urn:other" z:anchor="b" \1:x="1"><w:r>/)
    expect(xml).toContain('<z:sdt><z:sdtPr xmlns:w="urn:other"><w:x/></z:sdtPr><z:sdtContent><w:r>')
  })

  test.each<[string, (row: string) => string]>([
    ['its control', (row) => otherW(`<w:sdt><w:sdtPr/><w:sdtContent>${row}</w:sdtContent></w:sdt>`)],
    ['itself', otherW],
  ])('a row and its cells, where %s declares the prefix of the table as something else', async (_, wrap) => {
    const row = '<w:tr w:rsidR="00AA00AA" x="1"><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="100" w:type="dxa"/><w:noWrap/></w:tcPr><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc></w:tr>'
    const x = await editor(await bareDocx(para('One') + `<w:tbl xmlns:z="${W_NS}"><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>${wrap(row).replace(' x="1"', ' w:x="1"')}</w:tbl>` + para('End')))
    x.ed.input.sel = () => ({ a: { pa: '1.0.0.0', o: 0 }, f: { pa: '1.0.0.0', o: 0 } })
    x.ed.tableOp('rowBelow')
    const rows = [...(await saved(x)).matchAll(/<w:tr[ >][^]*?<\/w:tr>/g)].map((m) => m[0])
    expect(rows).toHaveLength(2)
    expect(rows[0]).toMatch(/^<w:tr(?=[^>]* xmlns:(\w+)="urn:other")(?=[^>]* z:rsidR="00AA00AA")[^>]* \1:x="1">/)
    for (const r of rows) expect(r).toContain('<z:noWrap/></w:tcPr>')
  })

  test('only what is declared on the elements open around the body counts, not a comment or an element closed before it', async () => {
    const x = await editor(await bareDocx(`<!-- xmlns:z="${W_NS}" --><?x xmlns:z="${W_NS}"?>` + para('One') + prefixed(control(para('Two') + para('Three')))))
    // (what is closed again before the body: w:background)
    x.doc.prefix = x.doc.prefix.replace('<w:body>', `<w:background xmlns:z="${W_NS}"/><w:background xmlns:z="${W_NS}"></w:background><w:body>`)
    expect(x.doc.prefix.match(/xmlns:z=/g)).toHaveLength(4)
    x.ed.deleteAcross({ pa: '0', o: 2 }, { pa: '1', o: 0 })
    const xml = holding(await saved(x), 'Two')
    expect(xml.startsWith('<w:p>')).toBe(true)
  })

  test('text typed in an empty paragraph, whose mark has properties with a prefix declared around them', async () => {
    const x = await editor(await bareDocx(para('One') + `<w:p><w:pPr xmlns:z="${W_NS}"><w:rPr><z:b/></w:rPr></w:pPr></w:p>`))
    opInsert(x.ed, at(1, 0), 'new')
    expect(await saved(x)).toContain(`<w:r><w:rPr><z:b xmlns:z="${W_NS}"/></w:rPr>`)
  })

  test('cells, rows and the tables in cells, each declaring its own', async () => {
    const cell = (text: string) => `<w:tc xmlns:z="${W_NS}"><z:tcPr><z:tcW z:w="100" z:type="dxa"/><z:shd z:val="clear" z:fill="FF0000"/></z:tcPr>${(para(text) + table([[`in ${text}`]]) + para('')).replaceAll('w:', 'z:')}</w:tc>`
    const row = (a: string, b: string) => `<w:tr>${cell(a)}${cell(b)}</w:tr>`
    const inRow = (xml: string) => xml.replaceAll(` xmlns:z="${W_NS}"`, '').replace('<w:tr>', `<w:tr xmlns:z="${W_NS}">`)
    const bySdt = (xml: string) => `<w:sdt xmlns:z="${W_NS}"><w:sdtPr/><w:sdtContent>${xml.replaceAll(` xmlns:z="${W_NS}"`, '').replace('<w:tr>', '<w:tr z:rsidR="00AA00AA">')}</w:sdtContent></w:sdt>`
    const x = await editor(await bareDocx(para('One') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid>${row('a', 'b')}${inRow(row('c', 'd'))}${bySdt(row('e', 'f'))}</w:tbl>` + para('End')))
    const step = async (kind: Parameters<DocxEditor['tableOp']>[0], pa: string) => {
      x.ed.input.sel = () => ({ a: { pa, o: 0 }, f: { pa, o: 0 } })
      x.ed.tableOp(kind)
      return saved(x)
    }
    expect((await step('rowBelow', '1.0.0.0')).match(/in [a-f]</g)).toHaveLength(6)
    expect((await step('colRight', '1.0.0.0')).match(/in [a-f]</g)).toHaveLength(6)
    expect(await step('rowAbove', '1.3.0.0')).toContain('rsidR="00AA00AA"')
    deleteTable(x, 1)
    await saved(x)
    undo(x)
    expect((await saved(x)).match(/in [a-f]</g)).toHaveLength(6)
  })
})

/** a number from 0 to 1, the same ones for a seed */
const random = (a: number) => () => {
  a = (a + 0x6d2b79f5) | 0
  let t = Math.imul(a ^ (a >>> 15), 1 | a)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}

/** `rich`: bookmarks around blocks, and controls (or alternate contents) that hold several tables and paragraphs too; and `sections` */
function randomBody(rnd: () => number, rich = false, sections = rich): string {
  let c = 0
  const name = (kind: string) => kind + String.fromCharCode(65 + c++)
  const p = () => para(name('P'), sections && rnd() < 0.15 ? SECT : '')
  const t = () => table([[name('T')]])
  const declaring = (xml: string) => {
    const k = rnd()
    return k < 0.2 ? otherW(control(xml)) : prefixed(control(xml), k < 0.7 ? 'z:' : '')
  }
  let xml = p()
  let open = 0
  for (let i = 2 + Math.floor(rnd() * 7); i > 0; i--) {
    if (rich && rnd() < 0.35) {
      xml += open ? end(open) : start(i)
      open = open ? 0 : i
    }
    const r = rnd()
    if (r < 0.4) xml += p()
    else if (r < 0.75) xml += t()
    else if (r < 0.9) xml += (rich && rnd() < 0.3 ? alternate : rnd() < 0.5 ? control : declaring)(rich ? Array.from({ length: 1 + Math.floor(rnd() * 4) }, () => (rnd() < 0.5 ? p() : t())).join('') : p() + (rnd() < 0.5 ? p() : ''))
    else xml += mark(100 + i)
  }
  return xml + (open ? end(open) : '')
}

/** the body's blocks by what they are in the file (`t`, `p`) or new (`n`) */
const names = (x: Open) => x.st.blocks.flatMap((b) => (b.t === 'p' ? [`p${b.pid}`] : b.t === 'tbl' ? [b.item === undefined ? `n${b.tid}` : `t${b.item}`] : []))

/** the blocks before each edge of a bookmark, and those in one content control with each block */
async function hidden(x: Open): Promise<Map<string, Set<string>>> {
  const ids = names(x)
  const out = new Map<string, Set<string>>()
  let i = 0
  let from = -1
  for (const [t] of (await body(await x.client.call('save'))).matchAll(/\[[^\]]*\]|<w:p>[^]*?<\/w:p>|<w:bookmark(?:Start|End) w:id="\d+"|<\/?w:sdt>/g)) {
    if (t === '<w:sdt>') from = i
    else if (t === '</w:sdt>') {
      for (const id of ids.slice(from, i)) out.set(id, new Set(ids.slice(from, i)))
      from = -1
    } else if (t.startsWith('<w:bookmark')) out.set(t, new Set(ids.slice(0, i)))
    else i++
  }
  return out
}

/** one edit, by the numbers drawn; what it was */
function randomStep(x: Open, rnd: () => number, i: number): string {
  const pick = <T>(xs: T[]) => xs[Math.floor(rnd() * xs.length)]
  const idx = (t: Block['t']) => x.st.blocks.flatMap((b, k) => (b.t === t ? [k] : []))
  const ps = idx('p')
  const ts = idx('tbl')
  const r = rnd()
  const some = () => (rnd() < 0.4 ? 99 : 1 + Math.floor(rnd() * 3))
  if (r < 0.3 && ts.length) {
    const bi = pick(ts)
    deleteTable(x, bi)
    return `delete table ${bi}`
  }
  if (r < 0.5 && ps.length > 1) {
    const k = Math.floor(rnd() * (ps.length - 1))
    const [a, b] = [ps[k], ps[Math.min(ps.length - 1, k + 1 + Math.floor(rnd() * 2))]]
    const to = (bi: number) => ({ pa: String(bi), o: Math.min(1, plen((x.st.blocks[bi] as Paragraph).runs as RRun[])) })
    if (x.ed.span(String(a), String(b))) opDelete(x.ed, { a: to(a), f: to(b) })
    else x.ed.deleteAcross(to(a), to(b))
    return `delete ${a} to ${b}`
  }
  if (r < 0.66 && ps.length) {
    const bi = pick(ps)
    const o = Math.min(plen((x.st.blocks[bi] as Paragraph).runs as RRun[]), Math.floor(rnd() * 3))
    if (r < 0.6) opEnter(x.ed, at(bi, o))
    else pasteTable(x, bi, o, `V${i}`)
    return `${r < 0.6 ? 'enter' : 'paste a table'} at ${bi}, ${o}`
  }
  const n = some()
  if (r < 0.88) undo(x, n)
  else redo(x, n)
  return `${r < 0.88 ? 'undo' : 'redo'} ${n}`
}

// (`ORDER_SEEDS=3000 bun test test/docx-block-order.test.ts -t random` tries more)
test('random deletions, joins, splits, pastes, undo and redo: the file has the editor\'s order, and what is not shown keeps its place', async () => {
  for (let seed = 1; seed <= Number(process.env.ORDER_SEEDS ?? 60); seed++) {
    const rnd = random(seed)
    const x = await editor(await bareDocx(randomBody(rnd, seed % 3 > 0)))
    const was = await hidden(x)
    const file = new Set(names(x))
    const steps = [`seed ${seed}`, short(await body(await x.client.call('save')))]
    const fail = (why: string) => new Error(`${steps.join('\n')}\n${why}`)
    for (let i = 0; i < 14; i++) {
      steps.push(`${randomStep(x, rnd, i)}: ${order(x.st.blocks).join(' ')}`)
      if (rnd() < 0.5) await settle(x.ed)
      if (i % 4 && i < 13) continue
      await settle(x.ed)
      const saved = await x.client.call('save')
      const [got, want] = [await reopened(saved), order(x.st.blocks)]
      if (got.join('\n') !== want.join('\n')) throw fail(`saved: ${got.join(' ')}`)
      const open = unbound(await partOf(saved))
      if (open.length) throw fail(`not declared: ${open.join(' ')}`)
      // what is worked out for the blocks around what moved is what the whole body gives
      const groups = [settled(x.doc), settled(x.doc, [[0, x.doc.items.length - 1]])].map((g) => JSON.stringify([...g].sort()))
      if (groups[0] !== groups[1]) throw fail(`not as the whole body gives it: ${groups.join(' ')}`)
      const now = await hidden(x)
      const here = names(x).filter((id) => file.has(id))
      for (const key of new Set([...was.keys(), ...now.keys()])) {
        // (a block that is gone, or is new)
        if (key[0] !== '<' && !here.includes(key)) continue
        const moved = here.filter((id) => !!now.get(key)?.has(id) !== !!was.get(key)?.has(id))
        if (moved.length) throw fail(`${key} against ${moved.join(' ')}: ${short(await body(saved))}`)
      }
    }
    x.client.destroy()
  }
}, 60_000)

describe('the order of a shared document', () => {
  async function join(hub: CollabHub, src: Blob, name: string, latency = () => 0, base = 0) {
    const x = await editor(src)
    x.ed.input.readSel = () => null
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
    const collab = startCollab(x.client, { transport: new MemoryTransport(hub, latency), room: 'r', user: { name }, base })
    rooms.push(collab)
    return { ...x, collab }
  }
  type Copy = Awaited<ReturnType<typeof join>>

  async function idle(...copies: Copy[]) {
    for (let i = 0; i < 1000; i++) {
      await Bun.sleep(2)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }

  /** every copy shows the same blocks, and saves them in that order, in the same bytes and with the same fingerprint */
  async function same(...copies: Copy[]): Promise<string[]> {
    await idle(...copies)
    const now = await check(copies[0])
    const xml = async (c: Copy) => partOf(await c.client.call('save'))
    const first = await xml(copies[0])
    const digest = await copies[0].client.call('collab.digest')
    for (const c of copies.slice(1)) {
      expect(await c.client.call('collab.digest')).toBe(digest)
      expect(await check(c)).toEqual(now)
      expect(await xml(c)).toBe(first)
    }
    return now
  }

  test('a table brought back: the other copy and one that joins after save the same file', async () => {
    const src = await bareDocx(para('One') + mark(1) + table([['t']]) + control(para('Two')) + para('Three'))
    const hub = new CollabHub()
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    deleteTable(a, 1)
    deleteText(a, 0, 1)
    expect(await same(a, b)).toEqual(['Owo', 'Three'])
    undo(a, 2)
    expect(await same(a, b, await join(hub, src, 'c'))).toEqual(['One', '[t]', 'Two', 'Three'])
  })

  test('the last table, after a control with text and a table, brought back in a room', async () => {
    const src = await bareDocx(control(para('M') + table([['a']])) + table([['b']]))
    const hub = new CollabHub()
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    deleteTable(a, 2)
    await idle(a, b)
    undo(a)
    expect(await same(a, b, await join(hub, src, 'c'))).toEqual(['M', '[a]', '[b]'])
  })

  test('a table pasted after a content control with two tables, or between them: one who joins from a snapshot has it there too', async () => {
    const src = await bareDocx(para('One') + control(table([['a']]) + table([['b']])) + para('Two'))
    const hub = new CollabHub()
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    pasteTable(a, 3, 0, 'v')
    await idle(a, b)
    deleteTable(b, 2)
    await idle(a, b)
    b.ed.undo()
    const live = await same(a, b, await join(hub, src, 'c'))
    const fresh = () => DocumentClient.open(src, { worker: false })
    const server = await fresh()
    clients.push(server)
    expect(hub.snapshot('r', await compact(server, { batches: hub.rooms.get('r')!.log, fresh }))).toBe(true)
    const d = await join(hub, src, 'd', () => 0, a.collab.session.rev)
    expect(await same(a, b, d)).toEqual(live)
    expect(short(await body(await d.client.call('save')))).toBe('One ( [a] [b] ) [v] Two')
    // (and an edit of theirs: the pasted table put between the two)
    const v = d.st.blocks[3] as Table
    const p = v.rows[0].cells[0].blocks[0] as Paragraph
    d.ed.replaceBlocks(2, 0, [{ ...v, tid: d.ed.nextPid++, rows: [{ ...v.rows[0], cells: [{ ...v.rows[0].cells[0], blocks: [{ ...p, pid: d.ed.nextPid++, from: p.pid }] }] }] }], null)
    await same(a, b, d)
    expect(short(await body(await a.client.call('save')))).toBe('One ( [a] [v] [b] ) [v] Two')
  })

  test('a table brought back beside a paragraph the other editor made in its place', async () => {
    const src = await bareDocx(para('One') + mark(1) + table([['t']]) + mark(2) + para('Two'))
    const hub = new CollabHub()
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    deleteTable(a, 1)
    await idle(a, b)
    opEnter(b.ed, at(0, 1))
    await idle(a, b)
    undo(a)
    const now = await same(a, b, await join(hub, src, 'c'))
    expect([...now].sort()).toEqual(['O', 'Two', '[t]', 'ne'])
  })

  test('a table at the end brought back after the other editor took away blocks before it', async () => {
    const src = await bareDocx(para('One') + table([['a']]) + para('Two') + para('Three') + table([['t']]))
    const hub = new CollabHub()
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    deleteTable(a, 4)
    await idle(a, b)
    b.ed.deleteAcross({ pa: '0', o: 1 }, { pa: '3', o: 1 })
    await idle(a, b)
    undo(a)
    expect(a.st.blocks.every(Boolean)).toBe(true)
    expect(await same(a, b)).toEqual(['Ohree', '[t]'])
    expect((a.st.blocks[1] as Table).tid).toBeDefined()
  })

  // (undone where the other editor joined paragraphs before it meanwhile; then the table is taken out and put after what the control holds)
  test.each<[string, string, number, [string, string], string, number, string]>([
    ['a table', para('One') + para('Two') + para('Three') + prefixed(control(table([['t']]) + para('Four'))) + para('Five') + para('Six') + para('Seven'), 3, ['0', '3'], 'Oour ( [t] ) Five Six Seven', 3, 'Oour Five Six [t] Seven'],
    ['the paragraph before it', para('One') + para('Two') + table([['t']]) + prefixed(control(para('Four') + para('Five'))) + para('Six'), 2, ['0', '1'], 'Owo [t] ( Four Five ) Six', 2, 'Owo Four [t] ( Five ) Six'],
    ['the paragraph before it, with no prefix', para('One') + para('Two') + table([['t']]) + prefixed(control(para('Four') + para('Five')), '') + para('Six'), 2, ['0', '1'], 'Owo [t] ( Four Five ) Six', 2, 'Owo Four [t] ( Five ) Six'],
  ])('%s written outside the content control that declares its prefix', async (_, xml, bi, [from, to], back, place, want) => {
    const src = await bareDocx(xml)
    const hub = new CollabHub()
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    deleteTable(a, bi)
    await idle(a, b)
    b.ed.deleteAcross({ pa: from, o: 1 }, { pa: to, o: 1 })
    await idle(a, b)
    undo(a)
    await same(a, b, await join(hub, src, 'c'))
    expect(short(await body(await a.client.call('save')))).toBe(back)
    const t = a.st.blocks[1]
    deleteTable(a, 1)
    await idle(a, b)
    a.ed.replaceBlocks(place, 0, [t], null)
    await same(a, b, await join(hub, src, 'd'))
    expect(short(await body(await a.client.call('save')))).toBe(want)
  })

  /** the first paragraph of `x`, split by a client that gives the new one what it likes for an id */
  const split = (x: Open, id: unknown): DocxOp => {
    const p = x.st.blocks[0] as Paragraph
    return { t: 'paras', before: [p.pid!], next: [p, { ...p, pid: id as number, from: p.pid, orig: [], edited: true }] }
  }

  test('an op with ids no client gives is refused by every copy, and by one that starts from it', async () => {
    const src = await bareDocx(para('One') + table([['t']]) + para('Two'))
    const hub = new CollabHub({ retain: 0 })
    const [a, b] = [await join(hub, src, 'a'), await join(hub, src, 'b')]
    await idle(a, b)
    const one = a.st.blocks[0] as Paragraph
    const t = a.st.blocks[1] as Table
    const cell = t.rows[0].cells[0]
    const holding = (blocks: Block[]): Table => ({ ...t, item: undefined, tid: 5_000, rows: [{ ...t.rows[0], cells: [{ ...cell, blocks }] }] })
    const odd = { ...one, pid: -1, from: one.pid, orig: [], edited: true }
    const put = (block: Block): DocxOp => ({ t: 'blocks', before: [], prev: { p: one.pid! }, next: [block] })
    const ops: DocxOp[] = [
      ...[-1, -2, 0, 1.5, NaN, '7', undefined].map((id) => split(a, id)),
      ...[{ ...t, tid: -2, item: undefined }, { ...t, tid: undefined, item: undefined }, { ...t, tid: 5_000, item: -2 }, { ...t, tid: 5_000, item: 1.5 }, holding([odd]), holding([holding([odd])])].map(put),
    ]
    const errors: unknown[] = []
    const said = console.error
    console.error = (...x: unknown[]) => void errors.push(x)
    try {
      // (a client that sends them: its own copy would refuse them as well)
      for (const op of ops) a.collab.session.push(op, null)
      expect(await same(a, b)).toEqual(['One', '[t]', 'Two'])
      expect(errors.length).toBeGreaterThanOrEqual(ops.length)
      // (and the room goes on: what is made of it for those who join later holds no more than the room did)
      const seq = a.collab.session.rev
      expect(hub.snapshot('r', { seq, ctx: a.collab.session.context(), init: ops.slice(0, 2) })).toBe(true)
      const seen = errors.length
      opEnter(b.ed, at(0, 1))
      expect(await same(a, b, await join(hub, src, 'c', () => 0, seq))).toEqual(['O', 'ne', '[t]', 'Two'])
      expect(errors.length).toBeGreaterThan(seen)
    } finally {
      console.error = said
    }
  })

  test('the worker takes no such id either, and its order ends whatever the ids are', async () => {
    const x = await editor(await bareDocx(para('One') + table([['t']]) + para('Two')))
    const spec = (pid: number) => ({ pid, from: 1, orig: [], parts: [[{ text: 'x' }]] })
    const grid = (pid: number) => ({ tid: 9, cols: [100], rows: [{ cells: [{ colSpan: 1, rowSpan: 1, paras: [spec(pid)] }] }] })
    await expect(x.client.call('docx.edit', { anchor: 1, list: [spec(1), spec(-2)] })).rejects.toThrow()
    await expect(x.client.call('docx.table', { tid: -2, anchor: 1, spec: grid(8) })).rejects.toThrow()
    await expect(x.client.call('docx.table', { tid: 9, anchor: 1, spec: grid(-1) })).rejects.toThrow()
    await expect(x.client.call('docx.table', { tid: 9, anchor: 1, spec: grid(9) })).rejects.toThrow()
    expect(await check(x)).toEqual(['One', '[t]', 'Two'])
    x.doc.groups.set('0:0', [1, -1, -2, -3])
    expect(x.doc.order().length).toBeLessThan(20)
  })

  test('random edits of two at once: both save the same file, in the order they show', async () => {
    // (471, 2751: a table came back a second time; 8815: a paragraph was moved past a table; 48762, 58740: paragraphs were there twice; 50132: the copies differed, #477)
    for (const seed of [...Array.from({ length: Number(process.env.ORDER_SEEDS ?? 12) }, (_, i) => i + 1), 471, 2751, 8815, 48762, 50132, 58740]) {
      const rnd = random(seed)
      const slow = random(seed + 99)
      const src = await bareDocx(randomBody(rnd, seed % 3 > 0, false))
      const hub = new CollabHub()
      const [a, b] = [await join(hub, src, 'a', () => slow() * 6), await join(hub, src, 'b', () => slow() * 6)]
      await idle(a, b)
      for (let i = 0; i < 12; i++) {
        randomStep(rnd() < 0.5 ? a : b, rnd, i)
        if (rnd() < 0.5) await Bun.sleep(rnd() * 8)
      }
      await same(a, b, await join(hub, src, 'c'))
      for (const c of rooms.splice(0)) c.close()
    }
  }, 60_000)
})
