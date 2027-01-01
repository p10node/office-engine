/**
 * OpenDocument text files saved as .odt (`nativeOdf`): what was edited is written into content.xml, the rest of the
 * file is what it was. `check` opens every saved file again and compares it with the document that was saved.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { unzipSync, zipSync } from 'fflate'
import { readFileSync } from 'node:fs'
import { startCollab } from '../src/collab'
import type { DocComment } from '../src/core/comments'
import { paraSpec } from '../src/core/docx/spec'
import type { Paragraph } from '../src/core/docx/types'
import { differsAt, unsound } from '../src/core/legacy/odf/odt-check'
import { docxToOdt } from '../src/core/legacy/odf/odt-write'
import { drawingOf } from '../src/core/legacy/odf/odt-write-inline'
import { parseRaw, rootEl } from '../src/core/raw'
import { DocumentClient } from '../src/core/worker/client'
import { parseXml } from '../src/core/xml'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { AUTO, ODT, odtFile, PNG, RICH, STYLES } from './odt-builder'
import { bytesOf, clients, closeAll, type Doc, open, plain, sound, textOf, zipOf } from './odt-check'

const fixture = (name: string) => new Blob([readFileSync(new URL(`./fixtures/legacy/${name}`, import.meta.url))])
const rich = () => odtFile(RICH)
const simple = (body: string, auto = '') => odtFile({ body, auto })
const P = (text: string, style = 'Standard') => `<text:p text:style-name="${style}">${text}</text:p>`

afterEach(closeAll)

/** the saved file, opened again, shows the document that was saved; and undoing everything gives the file back */
async function check(d: Doc, original: string) {
  const out = await d.save()
  sound(out.content)
  sound(out.styles || '<x/>')
  const again = await open(out.blob)
  expect(again.client.info.ext).toBe('odt')
  expect(again.st.blocks.map(plain)).toEqual(d.st.blocks.map(plain))
  const comments = async (c: DocumentClient) => (await c.call('comments.list')).map((x) => [x.author.name, x.text, !!x.done])
  expect(await comments(again.client)).toEqual(await comments(d.client))
  await d.undoAll()
  expect((await d.save()).content).toBe(original)
  return out
}
const contentOf = async (b: Blob) => (await zipOf(b)).text('content.xml')
/** what two texts do not have in common */
function diff(a: string, b: string) {
  let i = 0
  while (i < a.length && a[i] === b[i]) i++
  let j = 0
  while (j < Math.min(a.length, b.length) - i && a[a.length - 1 - j] === b[b.length - 1 - j]) j++
  return { was: a.slice(i, a.length - j), now: b.slice(i, b.length - j) }
}

describe('a file saved as it was opened', () => {
  for (const [name, src] of [
    ['sample.odt', () => fixture('sample.odt')],
    ['pandoc.odt', () => fixture('pandoc.odt')],
    ['textutil.odt', () => fixture('textutil.odt')],
    ['a document with everything', rich],
  ] as const)
    test(`${name}: the same bytes`, async () => {
      const file = await src()
      const d = await open(file)
      expect(d.client.info).toMatchObject({ kind: 'docx', converted: 'odt', ext: 'odt' })
      const out = await d.save()
      expect(out.blob.type).toBe(ODT)
      expect(await bytesOf(out.blob)).toEqual(await bytesOf(file))
      expect(d.warnings).toEqual([])
    })
})

describe('one edited paragraph', () => {
  test('namespaces declared with spaces around the sign are not declared again', async () => {
    const zip = await zipOf(await simple(P('hi there')))
    const spaced = (await zip.text('content.xml')).replaceAll('xmlns:text=', 'xmlns:text = ').replaceAll('xmlns:style=', 'xmlns:style\n=')
    const d = await open(await odtFile({ body: '', files: { 'content.xml': spaced } }))
    d.select('hi', 0, 2)
    d.ed.toggle('b')
    const { content } = await d.save()
    expect(content).toContain('fo:font-weight="bold"')
    for (const p of ['text', 'style', 'fo']) expect([p, content.match(new RegExp(`xmlns:${p}\\s*=`, 'g'))?.length]).toEqual([p, 1])
  })

  test('namespaces declared on an element that goes stay declared', async () => {
    const span = '<text:span officeooo:rsid="001">two</text:span>'
    const field = '<field:fieldmark-start text:name="f" field:type="t"/>x<field:fieldmark-end/>'
    for (const [uri, content] of [['officeooo="http://openoffice.org/2009/office"', span], ['field="urn:openoffice:names:experimental:ooo-ms-interop:xmlns:field:1.0"', field]]) {
      const file = await simple(P('one') + P(content).replace('<text:p ', `<text:p xmlns:${uri} `) + P('end'))
      const d = await open(file)
      await opBackspace(d.ed, { a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } })
      expect((await check(d, await contentOf(file))).content).toContain(`<text:p text:style-name="Standard">one${content}</text:p>`)
    }
    // (a prefix for two namespaces: its pieces cannot be put next to each other)
    const two = (n: number) => P(`p${n}<text:span xmlns:x="urn:x${n}" x:a="${n}">s</text:span>`)
    const d = await open(await simple(two(1) + two(2)))
    expect(d.client.info.ext).toBeUndefined()
    expect(d.warnings[0]).toContain('namespaces')
  })

  test('is the only thing that changes; every other entry is copied', async () => {
    const file = await rich()
    const was = await zipOf(file)
    const before = await was.text('content.xml')
    const d = await open(file)
    opInsert(d.ed, d.select('Between lists', 7), ' the')
    const out = await d.save()
    expect(out.content).toBe(before.replace('>Between lists<', '>Between the lists<'))
    expect(out.zip.list().map((e) => e.name)).toEqual(was.list().map((e) => e.name))
    expect(out.zip.list()[0]).toMatchObject({ name: 'mimetype', method: 0 })
    // (at the very start of the file, as file(1) and others look for it)
    expect(new TextDecoder().decode((await bytesOf(out.blob)).subarray(30, 38 + ODT.length))).toBe('mimetype' + ODT)
    for (const e of was.list()) if (e.name !== 'content.xml') expect(await out.zip.bytes(e.name)).toEqual(await was.bytes(e.name))
    expect(d.warnings).toEqual([])
  })

  test('keeps the elements in it: a comment, notes, fields, tracked changes, bookmarks, frames', async () => {
    const file = await rich()
    const before = await contentOf(file)
    for (const start of ['Chapter one', 'Commented', 'Notes', 'Fields', 'Tracked', '[img] picture', 'Column text one', 'Sub', 'Landscape', 'The end with']) {
      const d = await open(file)
      const pa = d.at(start)
      const p = d.st.blocks[Number(pa)] as Paragraph
      const o = p.runs.reduce((n, r) => n + (r.t === 'text' ? r.text.length : 1), 0)
      opInsert(d.ed, (d.ed.input.lastSel = { a: { pa, o }, f: { pa, o } }), '!')
      const { was, now } = diff(before, (await d.save()).content)
      expect([start, was, now]).toEqual([start, '', '!'])
      expect(d.warnings).toEqual([])
    }
  })

  test('undone and redone: from the document, not from a log of edits', async () => {
    const file = await rich()
    const before = await contentOf(file)
    const d = await open(file)
    opInsert(d.ed, d.select('Between', 7), 'X')
    await d.settle()
    d.select('Interrupting')
    d.ed.toggle('b')
    await d.settle()
    opEnter(d.ed, d.select('Number two', 6))
    await d.settle()
    const changed = (await d.save()).content
    await d.undoAll()
    expect((await d.save()).content).toBe(before)
    while (d.ed.canRedo) {
      d.ed.redo()
      await d.settle()
    }
    expect((await d.save()).content).toBe(changed)
  })
})

describe('text and its look', () => {
  const body = P('Some words here') + P('Second paragraph')
  const cases: [string, (ed: DocxEditor) => void, RegExp][] = [
    ['bold', (ed) => ed.toggle('b'), /fo:font-weight="bold"/],
    ['italic', (ed) => ed.toggle('i'), /fo:font-style="italic"/],
    ['underline', (ed) => ed.toggle('u'), /style:text-underline-style="solid"/],
    ['strike', (ed) => ed.toggle('strike'), /style:text-line-through-style="solid"/],
    ['size', (ed) => ed.setSize(20), /fo:font-size="20pt"/],
    ['color', (ed) => ed.setColor('#ff0000'), /fo:color="#ff0000"/],
    ['highlight', (ed) => ed.setHighlight('#ffff00'), /fo:background-color="#ffff00"/],
    ['font', (ed) => ed.setFont('Courier New'), /Courier New/],
  ]
  for (const [what, run, attr] of cases)
    test(what, async () => {
      const file = await simple(body)
      const d = await open(file)
      d.select('Some words', 5, 10)
      run(d.ed)
      await d.settle()
      const out = await check(d, await contentOf(file))
      const m = /Some <text:span text:style-name="([^"]+)">words<\/text:span> here/.exec(out.content)!
      expect(m).not.toBeNull()
      expect(new RegExp(`<style:style style:name="${m[1]}" style:family="text">.*?</style:style>`).exec(out.content)![0]).toMatch(attr)
      expect(out.content).toContain(P('Second paragraph'))
    })

  test('taken off again where a span gives it', async () => {
    const file = await rich()
    const d = await open(file)
    d.select('[img]First page', 12, 17)
    d.ed.toggle('b')
    await d.settle()
    await check(d, await contentOf(file))
  })

  test('new styles take no name that is used, whatever it is', async () => {
    const auto = ['T1', 'T2', 'P1', 'constructor', '__proto__'].map((n) => `<style:style style:name="${n}" style:family="text"><style:text-properties fo:color="#00ff00"/></style:style>`).join('')
    const file = await simple(`${P('Some <text:span text:style-name="constructor">green</text:span> and <text:span text:style-name="__proto__">more</text:span> words')}${P('Other', 'toString')}`, auto)
    const d = await open(file)
    d.select('Some green', 3, 13)
    d.ed.toggle('b')
    await d.settle()
    d.select('Other')
    d.ed.setPara({ align: 'center' })
    await d.settle()
    const out = await check(d, await contentOf(file))
    const names = [...out.content.matchAll(/<style:style style:name="([^"]+)"/g)].map((m) => m[1])
    expect(new Set(names).size).toBe(names.length)
    expect(names.length).toBeGreaterThan(5)
  })

  test('tabs, repeated spaces, line breaks and markup characters', async () => {
    const file = await simple(P('ab'))
    const d = await open(file)
    opInsert(d.ed, d.select('ab', 1), '\t<x>  & "q"   \u00a0]]>')
    await d.settle()
    const o = textOf(d.st.blocks[0] as Paragraph).length - 1
    opInsert(d.ed, d.select('a', o), '\n', { label: 'linebreak' })
    const out = await check(d, await contentOf(file))
    expect(out.content).toContain('a<text:tab/>&lt;x&gt; <text:s/>&amp; ')
    expect(out.content).toContain('<text:line-break/>b</text:p>')
  })

  test('a count of spaces is not made longer than it is read', async () => {
    const file = await simple(P('a<text:s text:c="999999999"/>b'))
    const d = await open(file)
    opInsert(d.ed, d.select('a', 1), 'x')
    const out = await d.save()
    expect(out.content.length).toBeLessThan((await contentOf(file)).length + 200)
  })

  test('hyperlinks: a new one, one changed, one removed', async () => {
    const file = await simple(P('See the site') + P('Old <text:a xlink:type="simple" xlink:href="https://example.com/a">link</text:a> here'))
    const d = await open(file)
    d.select('See the', 8, 12)
    await d.ed.setLink('https://example.com/?a=1&b=2')
    await d.settle()
    d.select('Old link', 4, 8)
    await d.ed.setLink('https://example.com/b')
    await d.settle()
    const out = await d.save()
    expect(out.content).toContain('xlink:href="https://example.com/?a=1&amp;b=2"')
    expect(out.content).toContain('xlink:href="https://example.com/b"')
    expect(out.content).not.toContain('https://example.com/a"')
    await check(d, await contentOf(file))
  })

  test('an element that is taken apart keeps its id once', async () => {
    const file = await simple(P('<text:span xml:id="span1" text:style-name="Emphasis">ABCDEF</text:span>'))
    const d = await open(file)
    d.select('ABC', 2, 4)
    await d.ed.setLink('https://example.com/')
    const { content } = await check(d, await contentOf(file))
    expect(content).toContain('<text:span xml:id="span1" text:style-name="Emphasis">AB</text:span><text:a')
    expect(content.match(/xml:id="span1"/g)?.length).toBe(1)
    expect(content.match(/<text:span[^>]* text:style-name="Emphasis"/g)?.length).toBe(3)
  })
})

describe('text its style shows in another case (fo:text-transform)', () => {
  const AUTO = ['capitalize', 'lowercase'].map((t) => `<style:style style:name="${t}" style:family="paragraph"><style:text-properties fo:text-transform="${t}"/></style:style><style:style style:name="T-${t}" style:family="text"><style:text-properties fo:text-transform="${t}"/></style:style>`).join('')
  /** the text of the file after some edits */
  const saved = async (body: string, ...edits: ((d: Doc) => unknown)[]) => {
    const file = await simple(body, AUTO)
    const d = await open(file)
    for (const edit of edits) {
      await edit(d)
      await d.settle()
    }
    const { content } = await d.save()
    await d.undoAll()
    expect(await bytesOf(await d.client.call('save'))).toEqual(await bytesOf(file))
    return /<office:text>(.*)<\/office:text>/s.exec(content)![1]
  }
  const C = (x: string) => P(x, 'capitalize')
  const L = (x: string) => P(x, 'lowercase')

  test('is saved as the file has it: around an edit, and in the word that is edited', async () => {
    const type = (text: string, at: number, what: string) => (d: Doc) => opInsert(d.ed, d.select(text, at), what)
    expect(await saved(C('hello big world'), type('Hello Big', 15, ' again'))).toBe(C('hello big world again'))
    expect(await saved(L('Hello BIG World'), type('hello big', 15, ' again'))).toBe(L('Hello BIG World again'))
    expect(await saved(C('hello big world'), type('Hello', 7, 'x'))).toBe(C('hello bxig world'))
    expect(await saved(L('Hello BIG World'), type('hello', 7, 'x'), type('hello', 13, 'y'))).toBe(L('Hello BxIG Woyrld'))
    // (what is typed stays as it was typed)
    expect(await saved(L('ONE'), type('one', 3, 'Two'))).toBe(L('ONETwo'))
    expect(await saved(C('hello big'), (d) => opDelete(d.ed, d.select('Hello', 0, 2)))).toBe(C('llo big'))
  })

  test('also in a span, when only another part of the paragraph is edited', async () => {
    const body = (last: string) => P(`plain <text:span text:style-name="T-lowercase">SOME Words</text:span> and <text:span text:style-name="T-capitalize">more of them</text:span>${last}`)
    expect(await saved(body(' end'), (d) => opInsert(d.ed, d.select('plain some words and More Of Them', 37), '!'))).toBe(body(' end!'))
  })

  test('with other formatting, split, and under another style', async () => {
    const bold = await saved(C('hello big world'), (d) => (d.select('Hello', 7, 11), d.ed.toggle('b')))
    expect(bold.replace(/<[^>]*>/g, '|')).toBe('|hello b|ig w|orld|')
    expect(await saved(L('Hello BIG World'), (d) => opEnter(d.ed, d.select('hello', 7)))).toBe(L('Hello B') + L('IG World'))
    // joined to text that is shown as it is: as it was shown there
    expect(await saved(P('Plain ') + C('hello big'), (d) => opBackspace(d.ed, d.select('Hello', 0)))).toContain('Hello Big')
    expect(await saved(C('one two') + C('three'), (d) => opBackspace(d.ed, d.select('Three', 0)))).toBe(C('one twothree'))
  })

  test('letters that look alike once shown are still told apart', async () => {
    const bold = await saved(L('ABab'), (d) => (d.select('abab', 2, 4), d.ed.toggle('b')))
    expect(bold.replace(/<[^>]*>/g, '')).toBe('ABab')
    expect(await saved(L('ABab'), (d) => opDelete(d.ed, d.select('abab', 0, 2)))).toBe(L('ab'))
    expect(await saved(L('abAB'), (d) => opDelete(d.ed, d.select('abab', 0, 2)))).toBe(L('AB'))
    // (one that has more letters in the other case, and one of two halves)
    expect(await saved(L('xİA 𐐀b'), (d) => opInsert(d.ed, d.select('xi', 7), '!'))).toBe(L('xİA 𐐀!b'))
  })

  test('what is typed among them, before them or after them', async () => {
    const type = (at: number, what: string) => (d: Doc) => opInsert(d.ed, { a: { pa: '0', o: at }, f: { pa: '0', o: at } }, what)
    expect(await saved(C('cat'), type(0, 'C'))).toBe(C('Ccat'))
    expect(await saved(L('AA'), type(0, 'aa'))).toBe(L('aaAA'))
    expect(await saved(C('a cat'), type(3, 'C'))).toBe(C('a cCat'))
    expect(await saved(L('ABC'), type(3, 'c'))).toBe(L('ABCc'))
    expect(await saved(L('ABCDE'), type(1, 'x'), type(3, 'y'))).toBe(L('AxByCDE'))
    expect(await saved(L('ABCDE'), (d) => opDelete(d.ed, d.select('abcde', 3, 4)), type(1, 'b'))).toBe(L('ABbCE'))
    expect(await saved(L('ABab'), (d) => opEnter(d.ed, d.select('abab', 2)))).toBe(L('AB') + L('ab'))
  })

  test('the Word document has it as it is shown', async () => {
    const d = await open(await simple(C('hello big world'), AUTO))
    const xml = await (await zipOf(await d.client.call('save', 'docx'))).text('word/document.xml')
    expect(xml.replace(/<[^>]*>/g, '')).toContain('Hello Big World')
    expect(xml).not.toContain('oeo')
  })
})

describe('paragraphs', () => {
  test('alignment, indents and spacing', async () => {
    const file = await simple(P('One') + P('Two') + P('Three'))
    const d = await open(file)
    d.select('Two')
    d.ed.setPara({ align: 'center' })
    await d.settle()
    d.ed.setPara({ line: 1.5 })
    await d.settle()
    d.ed.setPara({ after: 12, before: 6 })
    await d.settle()
    d.ed.indent(1)
    await d.settle()
    const out = await check(d, await contentOf(file))
    const name = /<text:p text:style-name="([^"]+)">Two/.exec(out.content)![1]
    const style = new RegExp(`<style:style style:name="${name}".*?</style:style>`).exec(out.content)![0]
    for (const a of ['fo:text-align="center"', 'fo:line-height="150%"', 'fo:margin-bottom="12pt"', 'fo:margin-top="6pt"', 'fo:margin-left="36pt"', 'style:parent-style-name="Standard"']) expect(style).toContain(a)
    expect(out.content).toContain(P('One'))
    expect(out.content).toContain(P('Three'))
  })

  test('split, joined, new and deleted ones', async () => {
    const file = await rich()
    const original = await contentOf(file)
    const steps: ((d: Doc) => void)[] = [
      (d) => opEnter(d.ed, d.select('Between lists', 7)),
      (d) => opBackspace(d.ed, { a: { pa: d.at('Interrupting'), o: 0 }, f: { pa: d.at('Interrupting'), o: 0 } }),
      (d) => opEnter(d.ed, d.select('Landscape', 4)),
      (d) => opEnter(d.ed, d.select('Column text two', 15)),
      (d) => opDelete(d.ed, { a: { pa: d.at('After a break'), o: 0 }, f: { pa: d.at('Tab'), o: 3 } }),
    ]
    for (const step of steps) {
      const d = await open(file)
      step(d)
      await d.settle()
      await check(d, original)
    }
  })

  test('nothing goes before what the text of a document begins with', async () => {
    // (LibreOffice writes the sequences into every file)
    const first =
      '<office:forms form:automatic-focus="false" form:apply-design-mode="false"/>' +
      `<text:tracked-changes><text:changed-region xml:id="c1" text:id="c1"><text:deletion><office:change-info><dc:creator>A</dc:creator><dc:date>2026-01-01T00:00:00</dc:date></office:change-info>${P('gone')}</text:deletion></text:changed-region></text:tracked-changes>` +
      '<text:variable-decls><text:variable-decl text:name="v" office:value-type="string"/></text:variable-decls>\n' +
      '<text:sequence-decls><text:sequence-decl text:display-outline-level="0" text:name="Table"/></text:sequence-decls>' +
      '<text:user-field-decls><text:user-field-decl text:name="u" office:value-type="string" office:string-value="x"/></text:user-field-decls>'
    const file = await simple(first + P('One two') + P('Three'))
    const before = await contentOf(file)
    const text = async (d: Doc) => /<office:text>(.*)<\/office:text>/s.exec((await check(d, before)).content)![1]
    const now = async (edit: (d: Doc) => void) => {
      const d = await open(file)
      edit(d)
      await d.settle()
      const xml = await text(d)
      expect(d.warnings).toEqual([])
      expect(xml.startsWith(first)).toBe(true)
      return xml.slice(first.length)
    }
    // split, and one put before it
    expect(await now((d) => opEnter(d.ed, d.select('One', 3)))).toBe(P('One') + P('<text:s/>two') + P('Three'))
    expect(await now((d) => opEnter(d.ed, d.select('One', 0)))).toBe('<text:p text:style-name="Standard"/>' + P('One two') + P('Three'))
    // joined with the next, the first of a list, a table
    expect(await now((d) => opDelete(d.ed, (d.ed.input.lastSel = { a: { pa: '0', o: 3 }, f: { pa: '1', o: 2 } })))).toBe(P('Oneree'))
    expect(await now((d) => (d.select('One', 0), d.ed.toggleList('bullet')))).toStartWith('<text:list ')
    expect(await now((d) => (d.select('One', 0), d.ed.insertTable(1, 1)))).toContain('<table:table ')
  })

  test('nor before what a cell begins with, nor after what the text ends with', async () => {
    const first = '<office:annotation><dc:creator>A</dc:creator><dc:date>2026-01-01T00:00:00</dc:date><text:p>Note</text:p></office:annotation><table:detective/>'
    const cell = (x: string) => `<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell office:value-type="string">${x}</table:table-cell></table:table-row></table:table>`
    const link = (n: number) => `<table:dde-link><office:dde-source office:dde-application="soffice" office:dde-topic="t${n}" office:dde-item="i"/><table:table table:name="D${n}"><table:table-column/><table:table-row><table:table-cell><text:p>linked ${n}</text:p></table:table-cell></table:table-row></table:table></table:dde-link>`
    const links = `<table:dde-links>${link(1)}${link(2)}</table:dde-links>`
    const file = await simple(cell(first + P('In cell')) + P('Last') + links)
    const before = await contentOf(file)
    let d = await open(file)
    // (the data of the links is not text of the document)
    expect(d.st.blocks.map((b) => (b.t === 'p' ? textOf(b) : b.t))).toEqual(['tbl', 'Last'])
    opEnter(d.ed, d.select('In cell', 2))
    expect((await check(d, before)).content).toContain(`${first}${P('In')}${P('<text:s/>cell')}</table:table-cell>`)
    d = await open(file)
    opEnter(d.ed, d.select('Last', 4))
    await d.settle()
    opInsert(d.ed, (d.ed.input.lastSel = { a: { pa: '2', o: 0 }, f: { pa: '2', o: 0 } }), 'More')
    expect((await check(d, before)).content).toContain(`${P('Last')}${P('More')}${links}</office:text>`)
  })

  test('styles: a heading made of a paragraph, a paragraph of a heading, one the file does not have', async () => {
    const file = await simple(P('Plain') + '<text:h text:style-name="Heading_20_1" text:outline-level="1">Head</text:h>' + P('Last'))
    const d = await open(file)
    d.select('Plain')
    await d.ed.applyCanon('h2')
    await d.settle()
    d.select('Head')
    await d.ed.applyCanon('normal')
    await d.settle()
    d.select('Last')
    await d.ed.applyCanon('h3')
    await d.settle()
    const out = await d.save()
    expect(out.content).toMatch(/<text:h text:style-name="Heading_20_2" text:outline-level="2" text:is-list-header="true">Plain<\/text:h>/)
    expect(out.content).toMatch(/<text:p text:style-name="[^"]+">Head<\/text:p>/)
    expect(out.content).toMatch(/<text:h text:style-name="[^"]+" text:outline-level="3">Last<\/text:h>/)
    const h3 = /text:style-name="([^"]+)" text:outline-level="3"/.exec(out.content)![1]
    expect(out.styles).toContain(`style:name="${h3}"`)
    const again = await open(out.blob)
    expect(again.st.blocks.map((b) => (b.t === 'p' ? [textOf(b), b.sid] : b.t))).toEqual(d.st.blocks.map((b) => (b.t === 'p' ? [textOf(b), b.sid] : b.t)))
  })

  test('one the file does not have, in a styles.xml with nothing in it', async () => {
    const root = /<office:document-styles[^>]*>/.exec(await (await zipOf(await rich())).text('styles.xml'))![0]
    const file = await odtFile({ body: P('One'), files: { 'styles.xml': `<?xml version="1.0" encoding="UTF-8"?>\n${root.replace(/ xmlns:(?!office)\w+="[^"]*"/g, '').replace('>', '/>')}` } })
    const d = await open(file)
    d.select('One')
    await d.ed.applyCanon('h3')
    const { styles } = await check(d, await contentOf(file))
    expect(styles).toMatch(/^<\?xml[^>]*>\n<office:document-styles [^>]*xmlns:style="[^>]*[^\/]><office:styles>.*<\/office:styles><\/office:document-styles>$/s)
  })

  test('the look of a named style', async () => {
    const file = await simple(P('Body', 'Text_20_body') + P('Plain'))
    const d = await open(file)
    const sid = (d.st.blocks[0] as Paragraph).sid
    d.ed.styled(await d.client.call('docx.styleSet', sid!, { b: true, color: '#0000ff' }))
    const out = await d.save()
    expect(out.content).toBe(await contentOf(file))
    const { was, now } = diff(await (await zipOf(file)).text('styles.xml'), out.styles)
    expect(was).toBe('')
    expect(now).toContain('fo:font-weight="bold"')
    expect(now).toContain('fo:color="#0000ff"')
  })

  test('the look of a named style, back to that of the style it is based on', async () => {
    const own = '<style:paragraph-properties fo:text-align="center" fo:margin-top="5pt"/><style:text-properties fo:color="#ff0000" fo:font-size="20pt" fo:font-weight="bold" fo:font-family="Arial" style:text-underline-style="solid" fo:background-color="#ffff00"/>'
    const file = await odtFile({ body: P('Body', 'Text_20_body') + P('Plain'), styles: STYLES.replace(/(style:name="Text_20_body"[^>]*>).*?(<\/style:style>)/s, `$1${own}$2`) })
    const back = { b: null, i: null, u: null, strike: null, sz: 12, color: null, hl: null, font: 'Liberation Serif', align: 'left', before: 0 } as const
    for (const look of [{ sz: 12, color: null }, { color: null }, { b: null }, { u: null }, { hl: null }, back] as const) {
      const d = await open(file)
      const sid = (d.st.blocks[0] as Paragraph).sid!
      const res = await d.client.call('docx.styleSet', sid, look)
      const again = await open((await d.save()).blob)
      const word = await open(await d.client.call('save', 'docx'), {}, 'a.docx')
      expect([look, again.st.blocks.map(plain)]).toEqual([look, word.st.blocks.map(plain)])
      await d.client.call('docx.styleSet', sid, res.undo)
      expect((await d.save()).styles).toBe(await (await zipOf(file)).text('styles.xml'))
    }
  })

  test('a page break the style of a paragraph puts after it', async () => {
    const auto = '<style:style style:name="PA" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:break-after="page"/></style:style>'
    const file = await simple(P('One') + P('Two', 'PA') + P('Three') + P('Four'), auto)
    const breaks = async (edit: (d: Doc) => unknown) => {
      const d = await open(file)
      await edit(d)
      const { blob } = await check(d, await contentOf(file))
      expect(d.warnings).toEqual([])
      return (await open(blob)).st.blocks.flatMap((b) => (b.t === 'p' && b.ps.pageBreakBefore ? [textOf(b)] : []))
    }
    // (the paragraph goes, the break stays with the one after it)
    expect(await breaks((d) => opBackspace(d.ed, d.select('Two', 0)))).toEqual(['Three'])
    expect(await breaks((d) => opEnter(d.ed, d.select('Two', 1)))).toEqual(['Three'])
    expect(await breaks((d) => opEnter(d.ed, d.select('Three', 2)))).toEqual(['Th'])
    expect(await breaks((d) => opBackspace(d.ed, d.select('Three', 0)))).toEqual([])
    expect(await breaks((d) => opInsert(d.ed, d.select('Three', 5), '!'))).toEqual(['Three!'])
  })

  test('a page break before a table: after the paragraph before it, or its own', async () => {
    const auto = '<style:style style:name="PA" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:break-after="page"/></style:style><style:style style:name="TB" style:family="table"><style:table-properties fo:break-before="page"/></style:style>'
    const table = (style = '') => `<table:table table:name="T"${style}><table:table-column/>${['a', 'b'].map((x) => `<table:table-row><table:table-cell>${P(x)}</table:table-cell></table:table-row>`).join('')}</table:table>${P('End')}`
    const tables = async (body: string, edit: (d: Doc) => unknown) => {
      const d = await open(await simple(body, auto))
      await edit(d)
      const { blob, content } = await d.save()
      expect(d.warnings).toEqual([])
      const { blocks } = (await open(blob)).st
      const t = blocks.find((b) => b.t === 'tbl')!
      return [JSON.stringify(t).includes('"pageBreakBefore":true'), content.includes('table:style-name="PA"') || content.includes('text:style-name="PA"')]
    }
    const after = P('One') + P('Two', 'PA') + table()
    expect(await tables(after, (d) => opBackspace(d.ed, d.select('Two', 0)))).toEqual([true, false])
    expect(await tables(after, (d) => (d.select('a', 0), d.ed.tableOp('rowAbove')))).toEqual([true, true])
    expect(await tables(after, (d) => (d.select('a', 0), d.ed.tableOp('delRow')))).toEqual([false, false])
    const own = P('One') + table(' table:style-name="TB"')
    expect(await tables(own, (d) => (d.select('a', 0), d.ed.tableOp('rowAbove')))).toEqual([true, false])
    expect(await tables(own, (d) => (d.select('a', 0), d.ed.tableOp('delRow')))).toEqual([false, false])
  })

  // LibreOffice takes some attributes as one: a style with a space above and none below has 0 below, whatever its parent says
  test('what LibreOffice keeps together is said together', async () => {
    let styles = STYLES.replace('</office:styles>', '<style:style style:name="Full" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-top="10pt" fo:margin-bottom="20pt" fo:text-align="center" fo:border="1pt solid #ff0000" fo:padding="3pt"/></style:style><style:style style:name="Full2" style:family="paragraph" style:parent-style-name="Full"/></office:styles>')
    const auto = '<style:style style:name="Own" style:family="paragraph" style:parent-style-name="Full"><style:paragraph-properties fo:text-align="end" style:justify-single-word="false"/></style:style>'
    const propsOf = async (edit: (d: Doc) => unknown, text = 'Two', style = 'Full') => {
      const d = await open(await odtFile({ body: P('One') + P(text, style), auto, styles }))
      d.select(text)
      await edit(d)
      const { content, styles: named } = await d.save()
      const name = new RegExp(`style-name="([^"]*)">${text}<`).exec(content)![1]
      return new RegExp(`<style:style style:name="${name}".*?<style:paragraph-properties([^>]*)>`, 's').exec(content + named)![1]
    }
    const both = async (props: Promise<string>, ...all: string[]) => {
      const said = await props
      for (const x of all) expect(said).toContain(x)
    }
    await both(propsOf((d) => d.ed.setPara({ before: 30 }, { before: 30 })), 'fo:margin-top="30pt"', 'fo:margin-bottom="20pt"')
    expect(await propsOf((d) => d.ed.setPara({ before: 30 }, { before: 30 }))).not.toContain('text-align')
    await both(propsOf((d) => d.ed.setPara({ align: 'center' }, { align: 'center' }), 'Two', 'Own'), 'fo:text-align="center"', 'style:justify-single-word="false"')
    // (a named style that is given another look)
    await both(propsOf(async (d) => d.ed.styled(await d.client.call('docx.styleSet', d.ed.para('1')!.sid!, { before: 30 })), 'Two', 'Full2'), 'fo:margin-top="30pt"', 'fo:margin-bottom="20pt"')
    // (0.08in is not 0)
    styles = styles.replace('fo:margin-bottom="20pt"', 'fo:margin-bottom="0.08in"')
    await both(propsOf((d) => d.ed.setPara({ before: 30 }, { before: 30 })), 'fo:margin-top="30pt"', 'fo:margin-bottom="0.08in"')
  })

  test('a field joined to a paragraph of another look keeps its own', async () => {
    const file = await simple(P('Bold ', 'P4') + P('<text:meta>meta <text:span text:style-name="T2">red</text:span></text:meta>') + P('end'), AUTO)
    const d = await open(file)
    await opBackspace(d.ed, { a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } })
    expect((await check(d, await contentOf(file))).content).toContain('<text:meta>meta <text:span text:style-name="T2">red</text:span></text:meta>')
  })

  test('sizes in percent of a style that is another one, or has another size', async () => {
    const styles = STYLES.replace('<style:style style:name="Emphasis"', '<style:style style:name="Rel" style:family="paragraph" style:parent-style-name="Text_20_body"><style:text-properties fo:font-size="150%"/></style:style>$&')
    const auto = AUTO + '<style:style style:name="PR" style:family="paragraph" style:parent-style-name="Text_20_body"><style:text-properties fo:font-size="200%"/></style:style><style:style style:name="TR" style:family="text"><style:text-properties fo:font-size="50%"/></style:style>'
    const file = await odtFile({ body: P('Body', 'Text_20_body') + P('half as large again', 'Rel') + P('twice, <text:span text:style-name="TR">once</text:span>', 'PR') + P('<text:span text:style-name="TR">half</text:span>'), auto, styles })
    for (const what of ['style', 'heading']) {
      const d = await open(file)
      if (what === 'style') await d.client.call('docx.styleSet', (d.st.blocks[0] as Paragraph).sid!, { sz: 20 })
      else for (const text of ['twice', 'half as', 'half']) {
        d.select(text)
        await d.ed.applyCanon('h1')
        await d.settle()
      }
      const again = await open((await d.save()).blob)
      const word = await open(await d.client.call('save', 'docx'), {}, 'a.docx')
      const sizes = (q: Doc) => q.st.blocks.map((b) => (b as Paragraph).runs.map((r) => (r as { s: { sz?: number } }).s.sz))
      expect([what, sizes(again)]).toEqual([what, sizes(word)])
    }
  })

  test('text that takes the look of a style, and the style that of the text', async () => {
    // (bold in the paragraph's own style, then in the named one: the text is still bold)
    const file = await simple(P('Bold one', 'P4') + P('Plain') + P('Other'), AUTO)
    for (const heading of [false, true]) {
      const d = await open(file)
      d.select('Bold one')
      if (heading) await d.ed.applyCanon('h3')
      await d.settle()
      d.select('Bold one')
      await d.ed.updateStyle((d.st.blocks[0] as Paragraph).sid!)
      await d.settle()
      const again = await open((await d.save()).blob)
      const word = await open(await d.client.call('save', 'docx'), {}, 'a.docx')
      expect(again.st.blocks.map(plain)).toEqual(word.st.blocks.map(plain))
      expect(((again.st.blocks[0] as Paragraph).runs[0] as { s: { b?: boolean } }).s.b).toBe(true)
    }
  })

  test('page and column breaks', async () => {
    const file = await simple(P('Before after') + P('Last'))
    const d = await open(file)
    d.select('Before', 7)
    d.ed.insertPageBreak()
    await d.settle()
    const out = await d.save()
    expect(out.content).toMatch(/fo:break-before="page"/)
    const again = await open(out.blob)
    expect(again.st.blocks.map((b) => b.t === 'p' && textOf(b)).filter(Boolean)).toEqual(['Before ', 'after', 'Last'])
  })
})

describe('lists', () => {
  test('new ones, bulleted and numbered, nested, and ended again', async () => {
    const file = await simple(['One', 'Two', 'Three', 'Four'].map((t) => P(t)).join(''))
    const d = await open(file)
    d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '2', o: 1 } }
    d.ed.toggleList('number')
    await d.settle()
    d.select('Two', 1)
    d.ed.indent(1)
    await d.settle()
    d.select('Four')
    d.ed.toggleList('bullet')
    await d.settle()
    const markers = d.st.blocks.map((b) => b.t === 'p' && b.marker?.text)
    const out = await check(d, await contentOf(file))
    expect(markers[0]).toBe('1.')
    expect(markers[2]).toBe('2.')
    expect(out.content).toMatch(/<text:list text:style-name="[^"]+"><text:list-item><text:p[^>]*>One<\/text:p><text:list><text:list-item><text:p[^>]*>Two<\/text:p><\/text:list-item><\/text:list><\/text:list-item><text:list-item><text:p[^>]*>Three<\/text:p><\/text:list-item><\/text:list>/)
  })

  test('an item put before a list of its numbering goes into it: two beside each other would each be numbered from the start', async () => {
    const level = (n: number) => `<text:list-level-style-number text:level="${n}" style:num-suffix="." style:num-format="1"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="space" fo:margin-left="${36 * n}pt"/></style:list-level-properties></text:list-level-style-number>`
    const auto = `<text:list-style style:name="N">${[1, 2, 3, 4].map(level).join('')}</text:list-style>`
    const item = (...x: string[]) => `<text:list-item>${x.join('')}</text:list-item>`
    const list = (...x: string[]) => `<text:list>${x.join('')}</text:list>`
    const top = (...x: string[]) => `<text:list text:style-name="N">${x.join('')}</text:list>`
    const indented = async (src: string, items: string, n: number) => {
      const file = await simple(src, auto)
      const d = await open(file)
      const pa = d.at(items)
      d.ed.input.lastSel = { a: { pa, o: 0 }, f: { pa: String(Number(pa) + n - 1), o: 1 } }
      d.ed.indent(1)
      await d.settle()
      const markers = d.st.blocks.flatMap((b) => (b.t === 'p' && b.marker ? [b.marker.text.trim()] : []))
      return { markers, xml: /<office:text>(.*)<\/office:text>/s.exec((await check(d, await contentOf(file))).content)![1] }
    }
    // the first of a list, further in than the next one; and two of them
    const three = top(item(P('A'), list(item(P('B')), item(P('C')), item(P('D')))), item(P('E')))
    expect(await indented(three, 'B', 1)).toEqual({ markers: ['1.', '1.', '2.', '3.', '2.'], xml: top(item(P('A'), list(item(list(item(P('B')))), item(P('C')), item(P('D')))), item(P('E'))) })
    expect(await indented(three, 'B', 2)).toEqual({ markers: ['1.', '1.', '2.', '2.', '2.'], xml: top(item(P('A'), list(item(list(item(P('B')), item(P('C')))), item(P('D')))), item(P('E'))) })
    // before a header, which can only be the first in its list: it goes on in the item, as LibreOffice writes it
    const header = top(item(P('A'), list(item(P('B'), list(`<text:list-header>${P('H')}</text:list-header>`, item(P('C')))), item(P('D')))))
    expect(await indented(header, 'B', 1)).toEqual({ markers: ['1.', '1.', '2.', '2.'], xml: top(item(P('A'), list(item(list(item(P('B'), P('H')), item(P('C')))), item(P('D'))))) })
    // the first paragraph of an item, and not the second
    expect(await indented(top(item(P('A'), P('B')), item(P('C'))), 'A', 1)).toEqual({ markers: ['1.', '2.'], xml: top(item(list(item(P('A'))), P('B')), item(P('C'))) })
    // into the list of its own old item
    expect(await indented(top(item(P('A'), list(item(P('B'), list(item(P('C')))), item(P('D'))))), 'B', 1)).toEqual({ markers: ['1.', '1.', '2.', '2.'], xml: top(item(P('A'), list(item(list(item(P('B')), item(P('C')))), item(P('D'))))) })
  })

  test('a list with something else in the middle of it goes on after that', async () => {
    const auto = `<text:list-style style:name="N">${[1, 2, 3].map((n) => `<text:list-level-style-number text:level="${n}" style:num-suffix="." style:num-format="1"/>`).join('')}</text:list-style>`
    const item = (...x: string[]) => `<text:list-item>${x.join('')}</text:list-item>`
    const markers = (d: Doc) => d.st.blocks.map((b) => (b.t === 'p' ? (b.marker?.text ?? '') + textOf(b) : ''))
    // the numbers start again at an item (off, and on again): the rest goes on from the part before, not from that one
    let file = await simple(`<text:list text:style-name="N">${['A', 'B', 'C', 'D'].map((t) => item(P(t))).join('')}</text:list>`, auto)
    let d = await open(file)
    for (let i = 0; i < 2; i++) {
      d.select('B', 0, 1)
      d.ed.toggleList('number')
      await d.settle()
    }
    expect(markers(d)).toEqual(['1.A', '1.B', '2.C', '3.D'])
    let { content } = await check(d, await contentOf(file))
    const id = /<text:list text:style-name="N" xml:id="([^"]+)">/.exec(content)![1]
    expect(content).toContain(`<text:list text:style-name="N" text:continue-list="${id}">${item(P('C'))}${item(P('D'))}</text:list>`)
    // a new item further in, right before one that is not: beside it, not in it (that one would lose its number)
    file = await simple(`<text:list text:style-name="N">${item(P('A'), `<text:list>${item(P('One two'))}</text:list>`)}${item(P('C'))}</text:list>`, auto)
    d = await open(file)
    opEnter(d.ed, d.select('One', 4))
    await d.settle()
    d.select('One', 0, 1)
    d.ed.toggleList('number')
    await d.settle()
    expect(markers(d)).toEqual(['1.A', 'One ', '1.two', '2.C'])
    ;({ content } = await check(d, await contentOf(file)))
    expect(content).toContain(`<text:list>${item(P('two'))}</text:list></text:list-item>${item(P('C'))}`)
  })

  test('levels that show no number, or are not in the style: the file stays as it is', async () => {
    const level = (n: number, fmt: string) => `<text:list-level-style-number text:level="${n}" style:num-format="${fmt}"${fmt && ' style:num-suffix="."'}/>`
    const auto = `<text:list-style style:name="E">${level(1, '1')}${level(2, 'a')}${level(3, '')}${level(4, '1')}</text:list-style><text:list-style style:name="T">${level(1, '1')}${level(2, 'a')}</text:list-style>`
    const item = (...x: string[]) => `<text:list-item>${x.join('')}</text:list-item>`
    const list = (...x: string[]) => `<text:list>${x.join('')}</text:list>`
    for (const style of ['E', 'T']) {
      const file = await simple(`<text:list text:style-name="${style}">${item(P('A'), list(item(list(item(P('X'), list(item(P('U')))), item(P('Y'), list(item(P('W')))))), item(P('B'))))}${item(P('C'), list(item(P('D'))))}</text:list>` + P('End'), auto)
      const before = await contentOf(file)
      const d = await open(file)
      expect(await bytesOf((await d.save()).blob)).toEqual(await bytesOf(file))
      opInsert(d.ed, d.select('End', 3), '!')
      expect((await check(d, before)).content).toBe(before.replace('End<', 'End!<'))
    }
  })

  test('lists of several styles, and ones that go on from others: numbered in the saved file as in the editor', async () => {
    const level = (n: number, fmt = '1', display = 1) => `<text:list-level-style-number text:level="${n}" style:num-format="${fmt}"${fmt && ' style:num-suffix="."'} text:display-levels="${display}"/>`
    const para = (name: string, list: string) => `<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="Standard" style:list-style-name="${list}"/>`
    const auto =
      `<text:list-style style:name="N">${[1, 2, 3, 4].map((n) => level(n)).join('')}</text:list-style><text:list-style style:name="E">${level(1)}${level(2, 'a')}${level(3)}</text:list-style>` +
      `<text:list-style style:name="Z">${level(1, '')}${level(2)}</text:list-style><text:list-style style:name="M">${level(1, '')}${level(2, '1', 2)}</text:list-style>${para('InZ', 'Z')}`
    const item = (...x: string[]) => `<text:list-item>${x.join('')}</text:list-item>`
    const list = (...x: string[]) => `<text:list>${x.join('')}</text:list>`
    const top = (style: string, attrs: string, ...x: string[]) => `<text:list text:style-name="${style}"${attrs}>${x.join('')}</text:list>`
    const numbered = (t: string) => `<text:numbered-paragraph text:list-id="n1">${P(t, 'InZ')}</text:numbered-paragraph>`
    const single = (t: string) => `<text:numbered-paragraph text:list-id="nn" text:style-name="N">${P(t)}</text:numbered-paragraph>`
    const heading = (t: string) => `<text:h text:style-name="Heading_20_1" text:outline-level="1">${t}</text:h>`
    const oneLevel = STYLES.replace(/<text:outline-style.*?<\/text:outline-style>/s, `<text:outline-style style:name="Outline">${level(1).replace('list-level-style-number', 'outline-level-style')}</text:outline-style>`)
    const indent = (d: Doc, t: string) => (d.select(t, 0, 1), d.ed.indent(1))
    const toggle = (d: Doc, t: string) => (d.select(t, 0, 1), d.ed.toggleList('number'))
    const markers = (d: Doc) => d.st.blocks.map((b) => (b.t === 'p' ? (b.marker?.text ?? '').trim() + textOf(b) : '')).join(' ')
    const between = `<table:table><table:table-column/><table:table-row><table:table-cell>${top('E', '', item(P('X')))}</table:table-cell></table:table-row></table:table>`
    const cases: { what: string; body: string; edits?: ((d: Doc) => void)[]; shows: string; has?: RegExp; not?: RegExp; styles?: string }[] = [
      { what: 'an item with a sublist of another style', body: top('N', '', item(P('A'), top('E', '', item(P('B')), item(P('C')))), item(P('D'))), edits: [(d) => indent(d, 'A')], shows: '1.A a.B b.C 2.D' },
      { what: 'an outline level without a number', body: heading('A') + heading('B') + heading('C'), edits: [(d) => indent(d, 'B')], shows: '1.A B 2.C', styles: oneLevel },
      { what: 'numbered paragraphs without a number: they cannot go on from a list', body: numbered('A') + top('N', '', item(P('B'))) + numbered('C'), shows: 'A 1.B C', not: /continue-/ },
      {
        what: 'what stands below a header',
        body: top('N', '', item(P('A'), list(item(P('B'), list(`<text:list-header>${P('H')}</text:list-header>`, item(P('C')), item(P('C2')))), item(P('D'))))),
        edits: [(d) => indent(d, 'B'), (d) => indent(d, 'C')],
        shows: '1.A 1.B H 1.C 2.C2 2.D',
        not: /<\/text:list-item><text:list-header>/,
      },
      { what: 'spaces around the = of an attribute', body: top('Z', ' xml:id = "l0"', item(P('A'))) + top('N', '', item(P('B'))) + top('Z', ' text:continue-numbering = "true"', item(P('C'))) + top('Z', ' text:continue-list = "l0"', item(P('D'))), shows: 'A 1.B C D' },
      {
        what: 'a new list before one that goes on from the last',
        body: top('N', '', item(P('A')), item(P('B')), item(P('C'))) + top('N', ' text:continue-numbering="true"', item(P('D'))),
        edits: [(d) => toggle(d, 'C'), (d) => toggle(d, 'C')],
        shows: '1.A 2.B 1.C 3.D',
        has: /text:continue-list="([^"]+)"/,
        not: /continue-numbering/,
      },
      // (LibreOffice goes on with text:continue-numbering only from the very last list)
      { what: 'with a list in a table between them', body: P('A') + between + P('D'), edits: [(d) => toggle(d, 'D'), (d) => toggle(d, 'A')], shows: '1.A  2.D', has: /xml:id="([^"]+)".*text:continue-list="\1"/s, not: /continue-numbering/ },
      { what: 'the list gone on from is no longer there', body: top('N', ' xml:id="l1"', item(P('A'))) + top('N', ' text:continue-list="l1"', item(P('D'))), edits: [(d) => toggle(d, 'A')], shows: 'A 1.D', not: /continue-/ },
      { what: 'and it went on from another', body: top('N', ' xml:id="l0"', item(P('Z'))) + top('N', ' xml:id="l1" text:continue-list="l0"', item(P('A'))) + top('N', ' text:continue-list="l1"', item(P('D'))), edits: [(d) => toggle(d, 'A')], shows: '1.Z A 2.D', has: /text:continue-list="l0"/ },
      {
        what: 'one of a chain is no longer there, and one with only a header went on from it',
        body: top('N', ' xml:id="zero"', item(P('Z'))) + top('N', ' xml:id="aa" text:continue-list="zero"', item(P('A'))) + top('N', ' xml:id="bb" text:continue-list="aa"', `<text:list-header>${P('H')}</text:list-header>`) + top('N', ' text:continue-list="bb"', item(P('B'))),
        edits: [(d) => toggle(d, 'A')],
        shows: '1.Z A H 2.B',
        has: /xml:id="bb" text:continue-list="zero"/,
      },
      { what: 'the one before it is no longer there: it does not go on from an earlier one', body: top('N', '', item(P('X'))) + top('N', '', item(P('A'))) + top('N', ' text:continue-numbering="true"', item(P('B'))), edits: [(d) => toggle(d, 'A')], shows: '1.X A 1.B', not: /continue-/ },
      { what: 'one that starts again itself, where nothing was changed', body: top('N', '', item(P('X'))) + top('N', ' text:continue-numbering="true"', item(P('A')).replace('>', ' text:start-value="4">')) + P('Last'), edits: [(d) => toggle(d, 'Last'), (d) => toggle(d, 'Last')], shows: '1.X 4.A Last', has: /text:continue-numbering="true"><text:list-item text:start-value="4">/ },
      { what: 'numbered paragraphs: one further in', body: single('A') + single('B') + single('C'), edits: [(d) => indent(d, 'A')], shows: '1.A 2.B 3.C', has: /<text:numbered-paragraph text:list-id="nn" text:level="2" text:style-name="N"><text:p/, not: /<text:list / },
      { what: 'numbered paragraphs: a new one', body: single('A') + single('BX') + single('C'), edits: [(d) => void opEnter(d.ed, d.select('BX', 1))], shows: '1.A 2.B 3.X 4.C', not: /<text:list / },
      { what: 'below a level without a number', body: top('M', '', item(P('A'), list(item(P('B')))), item(P('C'), list(item(P('D'))))), shows: 'A 1.B C 1.D' },
    ]
    for (const { what, body, edits = [], shows, has, not, styles } of cases) {
      const file = await odtFile({ auto, body, styles })
      const d = await open(file)
      expect([what, await bytesOf((await d.save()).blob)]).toEqual([what, await bytesOf(file)])
      for (const edit of edits) {
        edit(d)
        await d.settle()
      }
      expect([what, markers(d)]).toEqual([what, shows])
      const saved = await d.save()
      expect([what, markers(await open(saved.blob))]).toEqual([what, shows])
      // (the outline: a marker with nothing in it is none when read again)
      if (edits.length && !styles) await check(d, await contentOf(file))
      else await d.undoAll()
      expect((await d.save()).content).toBe(await contentOf(file))
      if (has) expect(saved.content).toMatch(has)
      if (not) expect(saved.content).not.toMatch(not)
    }
  })

  test('items of the file: added, moved in and out, taken out, deleted', async () => {
    const file = await rich()
    const original = await contentOf(file)
    const steps: ((d: Doc) => void)[] = [
      (d) => opEnter(d.ed, d.select('Number one', 10)),
      (d) => (d.select('Bullet two', 1), d.ed.indent(1)),
      (d) => (d.select('Nested b', 1), d.ed.indent(-1)),
      (d) => (d.select('Number two', 1), d.ed.toggleList('number')),
      (d) => (d.select('Bullet one', 1), d.ed.toggleList('bullet')),
      (d) => (d.select('Between lists', 1), d.ed.toggleList('number')),
      (d) => opDelete(d.ed, { a: { pa: d.at('Number one'), o: 0 }, f: { pa: d.at('Number two'), o: 0 } }),
      (d) => opEnter(d.ed, d.select('Number nine', 6)),
      (d) => (d.select('In cell', 1), d.ed.indent(1)),
    ]
    for (const [i, step] of steps.entries()) {
      const d = await open(file)
      step(d)
      await d.settle()
      const out = await check(d, original)
      // what was not touched is there as it was
      for (const s of ['<text:p text:style-name="P2">Deep</text:p>', '<text:p text:style-name="Text_20_body">Interrupting</text:p>']) expect([i, out.content.includes(s)]).toEqual([i, true])
    }
  })
})

describe('tables', () => {
  test('text of a cell: only its paragraph changes, and a value it no longer shows goes', async () => {
    const file = await rich()
    const before = await contentOf(file)
    const d = await open(file)
    opInsert(d.ed, d.select('Head A', 4), 'er')
    await d.settle()
    expect((await d.save()).content).toBe(before.replace('Head A<', 'Header A<'))
    opInsert(d.ed, d.select('3.5', 3), '1')
    const out = await check(d, before)
    expect(out.content).toContain('<text:p text:style-name="Standard">3.51</text:p>')
    expect(out.content).not.toContain('office:value="3.5"')
    // the table in a cell, and the header rows
    expect(out.content).toContain(/<table:table table:name="Inner".*?<\/table:table>/s.exec(before)![0])
    expect(out.content).toContain('<table:table-header-rows>')
  })

  test('rows and columns, merged cells, colors', async () => {
    const file = await rich()
    const original = await contentOf(file)
    for (const step of [
      (d: Doc) => d.ed.tableOp('rowBelow'),
      (d: Doc) => d.ed.tableOp('colRight'),
      (d: Doc) => d.ed.tableOp('delRow'),
      (d: Doc) => d.ed.setCellShade('#00ff00'),
    ]) {
      const d = await open(file)
      d.select('Last', 1)
      step(d)
      await d.settle()
      await check(d, original)
    }
  })

  test('a new one, and one deleted', async () => {
    const file = await rich()
    const d = await open(file)
    d.select('Between lists', 13)
    d.ed.insertTable(2, 3)
    await d.settle()
    d.select('Last', 1)
    d.ed.tableOp('delTable')
    await d.settle()
    const out = await d.save()
    expect(out.content.match(/<table:table /g)?.length).toBe(1)
    expect(out.content.match(/<table:table-cell /g)?.length).toBe(6)
    const again = await open(out.blob)
    expect(again.st.blocks.filter((b) => b.t === 'tbl').map((b) => b.t === 'tbl' && [b.rows.length, b.rows[0].cells.length])).toEqual([[2, 3]])
  })

  test('rows and cells that repeat are not written out without bound', async () => {
    const cell = `<table:table-cell table:number-columns-repeated="2">${P('r')}</table:table-cell>`
    const table = (rows: number) => `<table:table table:name="T"><table:table-column table:number-columns-repeated="2"/><table:table-row table:number-rows-repeated="${rows}">${cell}</table:table-row></table:table>${P('end')}`
    const few = await simple(table(3))
    const d = await open(few)
    opInsert(d.ed, d.select('r', 1), 'x')
    const out = await check(d, await contentOf(few))
    expect(out.content.match(/>rx?<\/text:p>/g)?.length).toBe(6)

    // what is not shown of the others stays with them: a formula, a value, a protection
    const sum = 'table:formula="ooow:1+1" office:value-type="float" office:value="2" table:protected="true"'
    for (const [rows, cols] of [[2, 1], [1, 2]]) {
      const file = await simple(`<table:table table:name="T"><table:table-column table:number-columns-repeated="${cols}"/><table:table-row table:number-rows-repeated="${rows}"><table:table-cell xml:id="c1" table:number-columns-repeated="${cols}" ${sum}>${P('2')}</table:table-cell></table:table-row></table:table>${P('end')}`)
      const d = await open(file)
      d.select('2', 0)
      d.ed.setCellShade('#00ff00')
      const { content } = await check(d, await contentOf(file))
      expect(content.split(sum).length).toBe(3)
      expect(content.match(/xml:id="c1"/g)?.length).toBe(1)
      d.select('2', 1)
      opInsert(d.ed, { a: { pa: rows > 1 ? '0.1.0.0' : '0.0.1.0', o: 1 }, f: { pa: rows > 1 ? '0.1.0.0' : '0.0.1.0', o: 1 } }, '0')
      const typed = (await check(d, await contentOf(file))).content
      expect(typed.split(sum).length).toBe(2)
      expect(typed.match(/table:protected="true"/g)?.length).toBe(2)
      expect(d.warnings).toEqual(['A table cell with a formula whose text was changed was saved as text'])
    }

    const many = await open(await simple(table(1e9)))
    opInsert(many.ed, many.select('r', 1), 'x')
    await expect(many.save()).rejects.toThrow('more rows or columns')
    await many.undoAll()
    opInsert(many.ed, many.select('end', 3), '!')
    expect((await many.save()).content).toContain('table:number-rows-repeated="1000000000"')
  })

  test('one with more columns than are shown: its cells are saved, its rows cannot be', async () => {
    const cells = Array.from({ length: 64 }, (_, i) => `<table:table-cell>${P(`c${i}`)}</table:table-cell>`).join('')
    const file = await simple(`<table:table table:name="T"><table:table-column table:number-columns-repeated="64"/><table:table-row>${cells}</table:table-row></table:table>${P('end')}`)
    const before = await contentOf(file)
    const d = await open(file)
    opInsert(d.ed, d.select('c5', 2), '!')
    expect((await check(d, before)).content).toBe(before.replace('>c5<', '>c5!<'))
    d.select('c5', 1)
    d.ed.tableOp('rowBelow')
    await expect(d.save()).rejects.toThrow('more rows or columns')
    // the cells beside repeated ones too
    const wide = await simple(`<table:table table:name="T"><table:table-column table:number-columns-repeated="64"/><table:table-row><table:table-cell>${P('own')}</table:table-cell><table:table-cell table:number-columns-repeated="63">${P('r')}</table:table-cell></table:table-row></table:table>${P('end')}`)
    const w = await open(wide)
    opInsert(w.ed, w.select('own', 3), '!')
    expect((await check(w, await contentOf(wide))).content).toBe((await contentOf(wide)).replace('>own<', '>own!<'))
    opInsert(w.ed, w.select('r', 1), '!')
    await expect(w.save()).rejects.toThrow('more rows or columns')
  })

  // LibreOffice writes such a row for a merged one of a .doc: a cell after more covered ones than are covered. It shows
  // that cell in the last column, and leaves out what stands in more cells than there are columns.
  test('a row with covered cells nothing covers: its cells stay within the columns', async () => {
    const cell = (x: string, a = '') => `<table:table-cell${a}>${P(x)}</table:table-cell>`
    const covered = '<table:covered-table-cell/>'
    const body = `<table:table table:name="T"><table:table-column/><table:table-column table:number-columns-repeated="2"/><table:table-row>${cell('a')}${cell('b')}${cell('c')}</table:table-row><table:table-row>${cell('wide', ' table:number-columns-spanned="2"')}${covered.repeat(3)}${cell('750')}</table:table-row></table:table>${P('end')}`
    const file = await simple(body)
    const wide = (xml: string) => {
      const count = (x: string, tag: RegExp, attr: string) => (x.match(tag) ?? []).reduce((a, t) => a + Number(new RegExp(` table:number-columns-${attr}="(\\d+)"`).exec(t)?.[1] ?? 1), 0)
      return xml.match(/<table:table-row.*?<\/table:table-row>/gs)!.filter((r) => count(r, /<table:table-cell[^>]*>/g, 'spanned') > count(xml, /<table:table-column[ />][^>]*>?/g, 'repeated')).length
    }
    expect(wide(await contentOf(file))).toBe(0)
    for (const [name, edit, extra] of [
      ['text', (d: Doc) => opInsert(d.ed, d.select('wide', 4), '!'), false],
      ['row', (d: Doc) => (d.select('a', 0), d.ed.tableOp('rowBelow')), false],
      ['row gone', (d: Doc) => (d.select('a', 0), d.ed.tableOp('delRow')), false],
      ['column', (d: Doc) => (d.select('a', 0), d.ed.tableOp('colLeft')), true],
      ['look of one of them', (d: Doc) => ((d.ed.input.lastSel = { a: { pa: '0.1.1.0', o: 0 }, f: { pa: '0.1.1.0', o: 0 } }), d.ed.setCellShade('#00ff00')), true],
      ['text in one of them', (d: Doc) => opInsert(d.ed, { a: { pa: '0.0.4.0', o: 0 }, f: { pa: '0.0.4.0', o: 0 } }, 'new'), true],
    ] as const) {
      const d = await open(file)
      await edit(d)
      const { content } = await check(d, await contentOf(file))
      expect([name, wide(content)]).toEqual([name, 0])
      expect(content).toContain('750')
      if (!extra) expect([name, content.split(covered).length]).toEqual([name, 4])
    }
  })

  test('a new cell does not take over what its neighbour is worked out from', async () => {
    const sum = 'table:formula="of:=1+1" office:value-type="float" office:value="2"'
    /** the cells that are worked out, as row.column */
    const worked = (xml: string) => [...xml.matchAll(/<table:table-row.*?<\/table:table-row>/gs)].flatMap(([row], r) => [...row.matchAll(/<table:table-cell[^>]*>/g)].flatMap(([cell], c) => (cell.includes(sum) ? [`${r}.${c}`] : [])))
    const at = (pa: string) => ({ a: { pa, o: 0 }, f: { pa, o: 0 } })
    for (const value of ['2', '']) {
      const file = await simple(`<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell ${sum} table:protected="true" xml:id="own">${P(value)}</table:table-cell></table:table-row></table:table>${P('end')}`)
      for (const [step, fresh, own] of [['rowBelow', '0.1.0.0', '0.0'], ['colRight', '0.0.1.0', '0.0'], ['rowAbove', '0.0.0.0', '1.0'], ['colLeft', '0.0.0.0', '0.1']] as const) {
        for (const typed of ['', '2', 'x']) {
          const d = await open(file)
          d.ed.input.lastSel = at('0.0.0.0')
          d.ed.tableOp(step)
          await d.settle()
          if (typed) await opInsert(d.ed, at(fresh), typed)
          const { content } = await check(d, await contentOf(file))
          expect([step, value, typed, worked(content)]).toEqual([step, value, typed, [own]])
          expect(content.match(/xml:id="own"/g)?.length).toBe(1)
          expect(d.warnings).toEqual([])
        }
      }
      // two steps before the save, and a new row made from a new one
      const d = await open(file)
      d.ed.input.lastSel = at('0.0.0.0')
      d.ed.tableOp('rowAbove')
      d.ed.input.lastSel = at('0.0.0.0')
      d.ed.tableOp('rowAbove')
      await d.settle()
      for (const pa of ['0.0.0.0', '0.1.0.0']) await opInsert(d.ed, at(pa), '2')
      expect(worked((await check(d, await contentOf(file))).content)).toEqual(['2.0'])
    }
  })

  test('what a repeated cell holds beside its text: each of them has it', async () => {
    const note = '<office:annotation office:name="n"><dc:creator>Bob</dc:creator><text:p xml:id="note">Note</text:p></office:annotation>'
    const section = `<text:section text:name="S" xml:id="s">${P('Words')}${P('More')}</text:section>`
    const file = await simple(`<table:table table:name="T"><table:table-column/><table:table-row table:number-rows-repeated="2"><table:table-cell>${note}${section}${P('After')}</table:table-cell></table:table-row></table:table>${P('end')}`)
    for (const edits of [[['0.0.0.0', 5]], [['0.1.0.0', 5]], [['0.0.0.0', 5], ['0.1.0.1', 4]], [['0.1.0.2', 5]]] as const) {
      const d = await open(file)
      for (const [pa, o] of edits) await opInsert(d.ed, { a: { pa, o }, f: { pa, o } }, '!')
      const { content } = await check(d, await contentOf(file))
      const cells = content.match(/<table:table-cell.*?<\/table:table-cell>/gs)!
      expect(cells.length).toBe(2)
      for (const cell of cells) expect(cell.replace(/<dc:.*?<\/dc:.*?>| (?:text:name|text:style-name|xml:id|office:name)="[^"]*"/g, '')).toMatch(/^<table:table-cell><office:annotation><text:p>Note<\/text:p><\/office:annotation><text:section><text:p>Words!?<\/text:p><text:p>More!?<\/text:p><\/text:section><text:p>After!?<\/text:p>/)
      expect(new Set(content.match(/<text:section [^>]*text:name="[^"]*"/g)).size).toBe(2)
    }
  })

  test('a repeated cell with a formula that is cleared: told', async () => {
    const file = await simple(`<table:table table:name="T"><table:table-column/><table:table-row table:number-rows-repeated="2"><table:table-cell table:formula="of:=1+1" office:value-type="float" office:value="2">${P('2')}</table:table-cell></table:table-row></table:table>${P('end')}`)
    for (const pa of ['0.0.0.0', '0.1.0.0']) {
      const d = await open(file)
      await opDelete(d.ed, { a: { pa, o: 0 }, f: { pa, o: 1 } })
      const { content } = await check(d, await contentOf(file))
      expect(content.match(/table:formula/g)?.length).toBe(1)
      expect(d.warnings).toEqual(['A table cell with a formula whose text was changed was saved as text'])
    }
  })

  test('a list that goes on from cell to cell: the numbers after a new row', async () => {
    const cell = (x: string) => `<table:table-cell>${x}</table:table-cell>`
    const list = (attrs: string, t: string) => `<text:list text:style-name="L2"${attrs}><text:list-item>${P(t, 'P3')}</text:list-item></text:list>`
    const row = (x: string) => `<table:table-row>${cell(x)}</table:table-row>`
    const file = await simple(`<table:table table:name="T"><table:table-column/>${row(list('', 'one'))}${row(P('no list'))}</table:table>${P('end')}`, AUTO)
    for (const step of [(d: Doc) => d.ed.tableOp('rowAbove'), (d: Doc) => d.ed.tableOp('rowBelow')]) {
      const d = await open(file)
      d.select('one', 0)
      step(d)
      await d.settle()
      await check(d, await contentOf(file))
    }
  })

  test('the empty paragraph shown between two: in the file once it is given something', async () => {
    const table = (n: number) => `<table:table table:name="T${n}"><table:table-column/><table:table-row><table:table-cell>${P(`cell${n}`)}</table:table-cell></table:table-row></table:table>`
    const file = await simple(table(1) + table(2) + P('end'))
    const steps: [string, (d: Doc) => unknown][] = [
      ['number', (d) => d.ed.toggleList('number')],
      ['alignment', (d) => d.ed.setPara({ align: 'center' }, { align: 'center' })],
      ['style', (d) => d.ed.applyCanon('h1')],
      ['bold', (d) => d.ed.toggle('b')],
      ['one more', (d) => opEnter(d.ed, d.ed.input.lastSel!)],
    ]
    for (const [name, step] of steps) {
      const d = await open(file)
      const at = { pa: '1', o: 0 }
      d.ed.input.lastSel = { a: at, f: at }
      await step(d)
      await d.settle()
      const { content } = await check(d, await contentOf(file))
      expect([name, /<\/table:table><(text:\w+)/.exec(content)?.[1]]).toEqual([name, name === 'number' ? 'text:list' : name === 'style' ? 'text:h' : 'text:p'])
    }
    // and the one a cell ends with
    const nested = await simple(`<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell>${table(1)}</table:table-cell></table:table-row></table:table>${P('end')}`)
    const d = await open(nested)
    const at = { pa: '0.0.0.1', o: 0 }
    opEnter(d.ed, { a: at, f: at })
    expect((await check(d, await contentOf(nested))).content).toMatch(/<\/table:table>(<text:p[^>]*\/>){2}<\/table:table-cell>/)
  })
})

describe('page numbers', () => {
  const i = '<text:page-number style:num-format="i">i</text:page-number>'
  const n = '<text:page-number style:num-format="1" text:page-adjust="1">1</text:page-number>'
  const m = '<text:page-number style:num-format="1">1</text:page-number>'
  const count = '<text:page-count style:num-format="1">3</text:page-count>'
  const text = async (d: Doc) => /<office:text>(.*)<\/office:text>/s.exec((await d.save()).content)![1]

  test('each stays the one it is', async () => {
    const line = `A${i}B${n}C${m}D${count}E`
    for (const [at, left] of [[1, `AB${n}C${m}D${count}E`], [3, `A${i}BC${m}D${count}E`], [5, `A${i}B${n}CD${count}E`], [7, `A${i}B${n}C${m}DE`]] as const) {
      const d = await open(await simple(P(line)))
      opDelete(d.ed, d.select('A', at, at + 1))
      expect(await text(d)).toBe(P(left))
      d.ed.undo()
      await d.settle()
      expect(await text(d)).toBe(P(line))
      expect(d.warnings).toEqual([])
    }
    // in another paragraph, and with text typed beside them
    const d = await open(await simple(P(line)))
    opEnter(d.ed, d.select('A', 2))
    await d.settle()
    opInsert(d.ed, d.select('B', 2), 'x')
    expect(await text(d)).toBe(P(`A${i}`) + P(`B${n}xC${m}D${count}E`))
    expect(d.warnings).toEqual([])
  })

  test('in the link it is in, while that is there', async () => {
    const a = (x: string) => `<text:a xlink:type="simple" xlink:href="https://a.example/">${x}</text:a>`
    // text before it, text on both sides, and nothing else in the link
    for (const x of [`A${a(`p${i}`)}B`, `A${a(`p${i}q`)}B`, `A${a(i)}B`]) {
      const d = await open(await simple(P(x)))
      opInsert(d.ed, d.select('A', 0), 'z')
      expect(await text(d)).toBe(P(`z${x}`))
      expect(d.warnings).toEqual([])
      await d.undoAll()
      expect(await text(d)).toBe(P(x))
    }
    // the text of the link deleted, the page number left: still a link
    const d = await open(await simple(P(`A${a(`p${i}`)}B`)))
    opDelete(d.ed, d.select('A', 1, 2))
    expect(await text(d)).toBe(P(`A${a(i)}B`))
  })

  test('a reference that is not one, from a peer: a page number as any other', async () => {
    for (const src of ['map', 'constructor', '__proto__', 'length', 0.5, -1, 99, null, {}]) {
      const d = await open(await simple(P(`A${i}B`)))
      const p = d.st.blocks[0] as Paragraph
      const spec = paraSpec([{ ...p, edited: true }])
      ;(spec.parts[0][1] as { src?: unknown }).src = [p.pid, src]
      await d.client.call('docx.edit', { anchor: p.pid!, list: [spec], want: true })
      expect(await text(d)).toBe(P('A<text:page-number text:select-page="current">1</text:page-number>B'))
    }
  })

  test('in the elements it is in', async () => {
    const auto = '<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>'
    const d = await open(await simple(P(`A${i}B<text:span text:style-name="T1">p. ${n}</text:span>C`), auto))
    opDelete(d.ed, d.select('A', 1, 2))
    expect(await text(d)).toBe(P(`AB<text:span text:style-name="T1">p. ${n}</text:span>C`))
  })
})

describe('pictures', () => {
  /** the browser's Image, which gives a picture's size, for one test (others look whether there is one) */
  const picture = () => {
    const g = globalThis as { Image?: unknown }
    const had = 'Image' in g
    const was = g.Image
    g.Image = class {
      naturalWidth = 40
      naturalHeight = 30
      onload?: () => void
      set src(_: string) {
        setTimeout(() => this.onload?.())
      }
    }
    return () => {
      if (had) g.Image = was
      else delete g.Image
    }
  }

  test('a new one is in the package and in the manifest; undone, both are the file’s', async () => {
    const restore = picture()
    try {
      const file = await rich()
      const d = await open(file)
      d.select('Between lists', 7)
      await d.ed.insertImages([new File([PNG], 'x.png', { type: 'image/png' })])
      const out = await d.save()
      const path = /xlink:href="(Pictures\/[0-9A-F]+\.png)"/.exec(out.content)![1]
      expect(await out.zip.bytes(path)).toEqual(PNG)
      expect(out.manifest).toContain(`<manifest:file-entry manifest:full-path="${path}" manifest:media-type="image/png"/>`)
      expect(out.zip.list()[0].name).toBe('mimetype')
      parseXml(out.manifest)
      const again = await open(out.blob)
      expect(again.st.blocks.map(plain)).toEqual(d.st.blocks.map(plain))
      await d.undoAll()
      expect(await bytesOf((await d.save()).blob)).toEqual(await bytesOf(file))
    } finally {
      restore()
    }
  })

  test('a deleted one leaves the package and the manifest, unless something else shows it', async () => {
    const d = await open(await rich())
    opDelete(d.ed, d.select('[img] picture', 0, 1))
    const out = await d.save()
    expect(out.content).not.toContain('Pictures/a.png')
    expect(out.zip.has('Pictures/a.png')).toBe(false)
    expect(out.manifest).not.toContain('Pictures/a.png')
    expect(out.manifest).toContain('Pictures/b.png')

    const img = (n: number) => `<draw:frame draw:name="i${n}" text:anchor-type="as-char" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>`
    const twice = await open(await odtFile({ body: P(`${img(1)}one`) + P(`${img(2)}two`), files: { 'Pictures/a.png': PNG } }))
    opDelete(twice.ed, twice.select('[img]one', 0, 1))
    expect((await twice.save()).zip.has('Pictures/a.png')).toBe(true)
  })

  const frame = (n: number, href = 'Pictures/a.png') => `<draw:frame draw:name="i${n}" text:anchor-type="as-char" svg:width="1in" svg:height="1in"><draw:image xlink:href="${href}"/></draw:frame>`
  const files = { 'Pictures/a.png': PNG }
  const body = (xml: string) => /<office:text>(.*)<\/office:text>/s.exec(xml)![1]

  test('a deleted link takes nothing of what it points to with it', async () => {
    for (const to of ['content.xml', 'styles.xml', './Pictures', 'META-INF/manifest.xml', '']) {
      const file = await odtFile({ body: P(`A<draw:a xlink:href="${to}" xlink:type="simple">${frame(1)}</draw:a>B${frame(2)}`), files })
      const d = await open(file)
      opDelete(d.ed, d.select('', 1, 2))
      const out = await d.save()
      expect(body(out.content)).toBe(P(`AB${frame(2)}`))
      expect(out.zip.list().map((e) => e.name)).toEqual((await zipOf(file)).list().map((e) => e.name))
    }
    // nor does a drawing that says a part of the package is its picture
    const d = await open(await odtFile({ body: P(`A${frame(1)}<draw:frame svg:width="1in" svg:height="1in"><draw:object xlink:href="./styles.xml"/><draw:image xlink:href="Pictures/a.png"/></draw:frame>`), files }))
    opDelete(d.ed, d.select('A', 1, 3))
    const out = await d.save()
    expect(out.zip.has('styles.xml')).toBe(true)
    expect(out.zip.has('Pictures/a.png')).toBe(false)
  })

  test('a deleted one that a style has as its background stays in the package', async () => {
    const bg = '<style:style style:name="BG" style:family="paragraph"><style:paragraph-properties><style:background-image xlink:href="Pictures/a.png" xlink:type="simple"/></style:paragraph-properties></style:style>'
    for (const parts of [{ auto: bg }, { styles: STYLES.replace('</office:styles>', `${bg}</office:styles>`) }]) {
      const d = await open(await odtFile({ body: P(`${frame(1)}hi`, 'BG'), files, ...parts }))
      opDelete(d.ed, d.select('', 0, 1))
      const out = await d.save()
      expect(body(out.content)).toBe(P('hi', 'BG'))
      expect(out.zip.has('Pictures/a.png')).toBe(true)
      expect(out.manifest).toContain('Pictures/a.png')
    }
  })

  test('drawings of a group: those that are left, where they are', async () => {
    const f = (n: number) => `<draw:frame draw:name="i${n}" svg:x="${n}in" svg:y="0in" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>`
    const line = '<draw:line svg:x1="0in" svg:y1="0in" svg:x2="1in" svg:y2="1in"/>'
    const g = (x: string, id = '') => `<draw:g text:anchor-type="as-char"${id}>${x}</draw:g>`
    const link = (x: string) => `<draw:a xlink:href="https://example.com/">${x}</draw:a>`
    const make = async (x: string) => open(await odtFile({ body: P(`hi${x}!`) + P('next'), files }))
    const saved = async (d: Doc) => {
      const out = await d.save()
      expect((await open(out.blob)).st.blocks.map(plain)).toEqual(d.st.blocks.map(plain))
      expect(d.warnings).toEqual([])
      return body(out.content)
    }
    const all = g(`<svg:title>G</svg:title>${f(1)}${line}${link(f(2))}${f(3)}`, ' draw:id="g"')
    for (const [at, left] of [[2, `<svg:title>G</svg:title>${line}${link(f(2))}${f(3)}`], [3, `<svg:title>G</svg:title>${f(1)}${line}${f(3)}`], [4, `<svg:title>G</svg:title>${f(1)}${line}${link(f(2))}`]] as const) {
      const d = await make(all)
      opDelete(d.ed, d.select('hi', at, at + 1))
      expect(await saved(d)).toBe(P(`hi${g(left, ' draw:id="g"')}!`) + P('next'))
      await d.undoAll()
      expect(body((await d.save()).content)).toBe(P(`hi${all}!`) + P('next'))
    }
    // all of them
    let d = await make(all)
    opDelete(d.ed, d.select('hi', 2, 5))
    expect(await saved(d)).toBe(P('hi!') + P('next'))
    // text between them, and a paragraph that ends there: two groups, of which one has the id
    d = await make(g(`${f(1)}${f(2)}`, ' draw:id="g"'))
    opInsert(d.ed, d.select('hi', 3), 'x')
    expect(await saved(d)).toBe(P(`hi${g(f(1), ' draw:id="g"')}x${g(f(2))}!`) + P('next'))
    d = await make(g(`${f(1)}${f(2)}`, ' draw:id="g"'))
    opEnter(d.ed, d.select('hi', 3))
    expect(await saved(d)).toBe(P(`hi${g(f(1), ' draw:id="g"')}`) + P(`${g(f(2))}!`) + P('next'))
    // another size of the second
    d = await make(g(`${f(1)}${f(2)}`))
    d.select('hi', 3, 4)
    d.ed.resizeImage(0.5)
    await d.settle()
    const out = await saved(d)
    expect(out).toContain(f(1))
    expect(out).toMatch(/draw:name="i2"[^>]*svg:width="36pt" svg:height="36pt"/)
  })

  test('drawings of a group that stands beside the paragraphs', async () => {
    const f = (n: number) => `<draw:frame draw:name="i${n}" svg:x="${n}in" svg:y="0in" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>`
    const g = (x: string) => `<draw:g text:anchor-type="page" text:anchor-page-number="1">${x}</draw:g>`
    const d = await open(await odtFile({ body: g(f(1) + f(2)) + P('text'), files }))
    opDelete(d.ed, d.select('', 0, 1))
    expect(body((await d.save()).content)).toBe(g(f(2)) + P('text'))
    d.ed.undo()
    await d.settle()
    expect(body((await d.save()).content)).toBe(g(f(1) + f(2)) + P('text'))
  })

  const object = (href: string, image: string) => `<draw:frame draw:name="o" text:anchor-type="as-char" svg:width="1in" svg:height="1in"><draw:object xlink:href="${href}"/><draw:image xlink:href="${image}"/></draw:frame>`
  const inner = async (body: string) => new TextEncoder().encode(await contentOf(await simple(body)))

  test('a deleted object takes its own document with it, and nothing beside it', async () => {
    const parts = { ...files, 'Pictures/b.png': PNG, 'Object 1/content.xml': await inner(P('x')), 'Object 1/styles.xml': await inner('') }
    for (const [href, gone] of [
      ['./Object%201', ['Object 1/content.xml', 'Object 1/styles.xml', 'Pictures/a.png']],
      // (a file beside the document, and a folder that is no document)
      ['../Object%201', ['Pictures/a.png']],
      ['/Object%201', ['Pictures/a.png']],
      ['./Pictures', ['Pictures/a.png']],
    ] as const) {
      const file = await odtFile({ body: P(`A${object(href, 'Pictures/a.png')}B`), files: parts })
      const d = await open(file)
      opDelete(d.ed, d.select('A', 1, 2))
      const out = await d.save()
      expect(body(out.content)).toBe(P('AB'))
      expect([href, (await zipOf(file)).list().map((e) => e.name).filter((n) => !out.zip.has(n)).sort()]).toEqual([href, [...gone]])
      for (const n of gone) expect(out.manifest).not.toContain(`"${n}"`)
      expect(out.manifest).toContain('"Pictures/b.png"')
    }
  })

  test('a deleted one that a document in the document shows stays, and so does what that one is kept for', async () => {
    const file = await odtFile({
      body: P(`A${frame(1)}${object('./Object%202', 'Pictures/c.png')}B`) + P(object('./Object 1', 'Pictures/b.png')),
      files: {
        ...files,
        'Pictures/b.png': PNG,
        'Pictures/c.png': PNG,
        'Pictures/d.png': PNG,
        // (the one that stays holds the second, and that one the picture)
        'Object 1/content.xml': await inner(P(object('../Object 2', '../Pictures/b.png'))),
        'Object 2/content.xml': await inner(P(frame(3, '../Pictures/a.png'))),
      },
    })
    const d = await open(file)
    opDelete(d.ed, d.select('A', 1, 3))
    const out = await d.save()
    expect((await zipOf(file)).list().map((e) => e.name).filter((n) => !out.zip.has(n))).toEqual(['Pictures/c.png'])
    // one that cannot be read may need anything
    const odd = await open(await odtFile({ body: P(`A${frame(1)}B`), files: { ...files, 'Object 1/content.xml': new TextEncoder().encode('<a><b></a') } }))
    opDelete(odd.ed, odd.select('A', 1, 2))
    expect((await odd.save()).zip.has('Pictures/a.png')).toBe(true)
    // nor one packed in a way that is not known
    const packed = await bytesOf(await odtFile({ body: P(`A${frame(1)}B`), files: { ...files, 'Object 1/content.xml': await inner(P('x')) } }))
    const view = new DataView(packed.buffer, packed.byteOffset, packed.length)
    const name = new TextEncoder().encode('Object 1/content.xml')
    for (let i = 0; i + 46 + name.length <= packed.length; i++) {
      const at = view.getUint32(i, true) === 0x02014b50 ? 46 : view.getUint32(i, true) === 0x04034b50 ? 30 : 0
      if (at && name.every((c, k) => packed[i + at + k] === c)) view.setUint16(i + (at === 46 ? 10 : 8), 12, true)
    }
    const zipped = await open(new Blob([packed]))
    opDelete(zipped.ed, zipped.select('A', 1, 2))
    expect((await zipped.save()).zip.has('Pictures/a.png')).toBe(true)
  })

  test('a marked place cut by a new paragraph still starts before it ends', async () => {
    for (const [mark, attrs] of [['toc-mark', 'text:id="m"'], ['reference-mark', 'text:name="m"']]) {
      const file = await simple(P(`a<text:${mark}-start ${attrs}/>bcd<text:${mark}-end ${attrs}/>e`))
      const d = await open(file)
      await opEnter(d.ed, d.select('abcde', 3))
      const { content } = await check(d, await contentOf(file))
      expect(content).toContain(`${P(`a<text:${mark}-start ${attrs}/>bc<text:${mark}-end ${attrs}/>`)}${P('de')}`)
    }
  })

  test('two lines with a marked place each, joined: each is around its own text', async () => {
    const place = (name: string, text: string) => `<text:reference-mark-start text:name="${name}"/>${text}<text:reference-mark-end text:name="${name}"/>`
    const file = await simple(P(`a${place('m', 'bb')}c`) + P(`d${place('n', 'ee')}f`))
    const d = await open(file)
    opBackspace(d.ed, d.select('deef', 0))
    const { content } = await check(d, await contentOf(file))
    expect(content).toContain(P(`a${place('m', 'bb')}cd${place('n', 'ee')}f`))
  })

  test('a row that repeats, taken apart: ids and names stay with one of its rows', async () => {
    const nested = `<table:table table:name="N" xml:id="n"><table:table-column xml:id="col"/><table:table-row xml:id="row"><table:table-cell xml:id="cell">${P('in<text:bookmark text:name="b"/>')}</table:table-cell></table:table-row></table:table>`
    const section = `<text:section text:name="S">${P('a<text:toc-mark-start text:id="m" text:outline-level="1"/>bc<text:toc-mark-end text:id="m"/>d')}</text:section>`
    const cell = (x: string) => `<table:table-cell>${x}</table:table-cell>`
    const file = await simple(`<table:table table:name="T"><table:table-column table:number-columns-repeated="3"/><table:table-row table:number-rows-repeated="3">${cell(nested + P('n'))}${cell(section)}${cell(P('x'))}</table:table-row></table:table>${P('end')}`)
    const d = await open(file)
    await opInsert(d.ed, d.select('x', 1), 'y')
    const { content } = await check(d, await contentOf(file))
    for (const id of ['n', 'col', 'row', 'cell']) expect(content.split(`xml:id="${id}"`).length, id).toBe(2)
    for (const el of ['table:table', 'text:section']) {
      const names = [...content.matchAll(new RegExp(`<${el} [^>]*?(?:text|table):name="([^"]*)"`, 'g'))].map((m) => m[1])
      expect(new Set(names).size, el).toBe(names.length)
    }
    expect(content.match(/<text:toc-mark-[^>]*>/g)).toEqual(['<text:toc-mark-start text:id="m" text:outline-level="1"/>', '<text:toc-mark-end text:id="m"/>'])
  })

  test('a drawing of a group in a row that repeats: in that row alone', async () => {
    const f = (n: number) => `<draw:frame draw:name="i${n}" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>`
    const g = (x: string) => `<draw:g text:anchor-type="as-char">${x}</draw:g>`
    const row = '<table:table-row table:number-rows-repeated="3">'
    const file = await odtFile({ body: `<table:table table:name="T"><table:table-column/>${row}<table:table-cell office:value-type="string">${P(`A${g(f(1) + f(2))}B`)}</table:table-cell></table:table-row></table:table>${P('end')}`, files })
    for (const r of [0, 1, 2]) {
      const d = await open(file)
      const bi = d.st.blocks.findIndex((b) => b.t === 'tbl')
      const pa = `${bi}.${r}.0.0`
      opDelete(d.ed, (d.ed.input.lastSel = { a: { pa, o: 1 }, f: { pa, o: 2 } }))
      const out = await check(d, await contentOf(file))
      expect(d.warnings).toEqual([])
      expect(out.content.match(/<draw:g .*?<\/draw:g>/g)!.map((x) => x.match(/i\d/g)!.join()).includes('i2')).toBe(true)
    }
  })

  test('a group in two parts: what is not shown of it is in one of them; a copy has it too', async () => {
    const f = (n: number) => `<draw:frame draw:name="i${n}" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>`
    const line = '<draw:line svg:x1="0in" svg:y1="0in" svg:x2="1in" svg:y2="1in"/>'
    const g = (x: string) => `<draw:g text:anchor-type="as-char">${x}</draw:g>`
    const make = async () => open(await odtFile({ body: P(`A${g(f(1) + line + f(2) + g(line) + f(3))}B`), files }))
    let d = await make()
    opInsert(d.ed, d.select('A', 2), 'x')
    opInsert(d.ed, d.select('A', 4), 'y')
    expect(body((await d.save()).content)).toBe(P(`A${g(f(1) + line + g(line))}x${g(f(2))}y${g(f(3))}B`))
    // the first part goes: the next has it
    opDelete(d.ed, d.select('A', 1, 2))
    expect(body((await d.save()).content)).toBe(P(`Ax${g(line + f(2) + g(line))}y${g(f(3))}B`))
    // the paragraph, twice
    d = await make()
    const p = d.st.blocks[0] as Paragraph
    const runs = p.runs.filter((r) => r.t !== 'text')
    await d.client.call('docx.edit', { anchor: p.pid!, list: [paraSpec([{ ...p, edited: true, runs: [p.runs[0], ...runs.slice(1), p.runs[p.runs.length - 1], ...runs.slice(1)] }])], want: true })
    expect(body((await d.save()).content)).toBe(P(`A${g(line + f(2) + g(line) + f(3))}B${g(line + f(2) + g(line) + f(3))}`))
    // the group (as it was, and without a drawing), and a copy of it in parts
    d = await make()
    const q = d.st.blocks[0] as Paragraph
    const [a, b] = [q.runs[0], q.runs[q.runs.length - 1]]
    const all = q.runs.slice(1, -1)
    await d.client.call('docx.edit', { anchor: q.pid!, list: [paraSpec([{ ...q, edited: true, runs: [a, ...all, b, all[0], b, ...all.slice(1)] }])], want: true })
    expect(body((await d.save()).content)).toBe(P(`A${g(f(1) + line + f(2) + g(line) + f(3))}B${g(f(1) + line + g(line))}B${g(f(2) + f(3))}`))
    await d.client.call('docx.edit', { anchor: q.pid!, list: [paraSpec([{ ...q, edited: true, runs: [a, all[0], all[2], b, all[0], b, all[2]] }])], want: true })
    expect(body((await d.save()).content)).toBe(P(`A${g(f(1) + line + g(line) + f(3))}B${g(f(1) + line + g(line))}B${g(f(3))}`))
  })

  /** a manifest whose elements have no prefix, and their attributes `p` */
  const defaults = (xml: string, p: string) => xml.replace(/(<\/?)manifest:/g, '$1').replace(/\smanifest:/g, ` ${p}:`).replace(/xmlns:manifest="([^"]+)"/, `xmlns="$1" xmlns:${p}="$1"`)

  test('the manifest: comments, spaces and a list with one tag; damaged, nothing is saved', async () => {
    const restore = picture()
    try {
      const whole = await (await zipOf(await simple(P('text')))).text('META-INF/manifest.xml')
      const insert = async (manifest: string) => {
        const d = await open(await odtFile({ body: P('text'), files: { 'META-INF/manifest.xml': manifest } }))
        d.select('text', 2)
        await d.ed.insertImages([new File([PNG], 'x.png', { type: 'image/png' })])
        return d.save()
      }
      // (a prefix each entry says for itself)
      const locals = defaults(whole, 'm').replace(/ xmlns:m="[^"]+" m:version="[^"]+"/, '').replaceAll('<file-entry', '<file-entry xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"')
      for (const manifest of [`${whole}<!-- </manifest:manifest> end -->\n`, whole.replace(/<manifest:manifest([^>]*)>.*$/s, '<manifest:manifest$1/>'), whole.replace(/(<\/?|\s)manifest:/g, '$1m:').replace('xmlns:manifest=', 'xmlns:m='), defaults(whole, 'm'), locals, defaults(whole, 'm').replace(/<file-entry[^>]*\/>\s*/g, '')]) {
        const out = await insert(manifest)
        const path = /xlink:href="(Pictures\/[0-9A-F]+\.png)"/.exec(out.content)![1]
        parseXml(out.manifest)
        expect(out.manifest.split(`full-path="${path}"`).length).toBe(2)
        // (the prefix of its attributes is one the entry, or the list around it, says)
        const [, entry, prefix] = /(<[^<]*?\s([\w.-]+):full-path="Pictures[^>]*>)/.exec(out.manifest)!
        expect(/<(?:[\w.-]+:)?manifest\s[^>]*>/.exec(out.manifest)![0] + entry).toContain(` xmlns:${prefix}="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"`)
        if (manifest.includes('end -->')) expect(out.manifest).toEndWith('<!-- </manifest:manifest> end -->\n')
      }
      await expect(insert(whole.replace('</manifest:manifest>', ''))).rejects.toThrow('manifest.xml')
    } finally {
      restore()
    }
    // (it took a second at 40,000 spaces, and grew with their square; an edit of text does not touch it at all)
    const slow = (await (await zipOf(await simple(P('text')))).text('META-INF/manifest.xml')).replace('</manifest:manifest>', `${' '.repeat(400_000)}</manifest:manifest>`)
    const d = await open(await odtFile({ body: P(`${frame(1)}text`), files: { ...files, 'META-INF/manifest.xml': slow } }))
    opDelete(d.ed, d.select('', 0, 1))
    await d.settle()
    const t = performance.now()
    await d.save()
    expect(performance.now() - t).toBeLessThan(3000)
  })

  test('a new one never takes the place of another the file has under its name', async () => {
    const restore = picture()
    try {
      const insert = async (has: Record<string, Uint8Array>) => {
        const d = await open(await odtFile({ body: P('text'), files: has }))
        d.select('text', 2)
        await d.ed.insertImages([new File([PNG], 'x.png', { type: 'image/png' })])
        const out = await d.save()
        return { out, path: /xlink:href="(Pictures\/[^"]+)"/.exec(out.content)![1] }
      }
      const { path } = await insert({})
      const same = await insert({ [path]: PNG })
      expect(same.path).toBe(path)
      const other = new Uint8Array([...PNG, 1])
      const { out, path: free } = await insert({ [path]: other })
      expect(free).not.toBe(path)
      expect(await out.zip.bytes(free)).toEqual(PNG)
      expect(await out.zip.bytes(path)).toEqual(other)
      for (const p of [path, free]) expect(out.manifest).toContain(`full-path="${p}"`)
    } finally {
      restore()
    }
  })

  test('a new one the file has already, under a name in other letters', async () => {
    const restore = picture()
    try {
      const insert = async (has: Record<string, Uint8Array>) => {
        const d = await open(await odtFile({ body: P('text'), files: has }))
        d.select('text', 2)
        await d.ed.insertImages([new File([PNG], 'x.png', { type: 'image/png' })])
        const out = await d.save()
        return { out, path: /xlink:href="([^"]+)"/.exec(out.content)![1] }
      }
      const name = (await insert({})).path.toLowerCase()
      const { out, path } = await insert({ [name]: PNG })
      expect(path).toBe(name)
      expect(out.manifest.match(/full-path="pictures[^"]*"/gi)).toEqual([`full-path="${name}"`])
    } finally {
      restore()
    }
  })

  test('one in a cell that is anchored to the page: deleted, resized, in a row that repeats', async () => {
    const frame = (id: string) => `<draw:frame draw:name="${id}" text:anchor-type="page" text:anchor-page-number="1" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png" xlink:type="simple"/></draw:frame>`
    const table = (repeat: string) => `<table:table table:name="T"><table:table-column/><table:table-row${repeat}><table:table-cell>${frame('F')}${P('text')}</table:table-cell></table:table-row></table:table>${P('end')}`
    const files = { 'Pictures/a.png': PNG }
    const at = (pa: string) => ({ a: { pa, o: 0 }, f: { pa, o: 1 } })
    for (const [repeat, pa] of [['', '0.0.0.0'], [' table:number-rows-repeated="2"', '0.0.0.0'], [' table:number-rows-repeated="2"', '0.1.0.0']]) {
      const file = await odtFile({ body: table(repeat), files })
      const left = (xml: string) => [...xml.matchAll(/<draw:frame [^>]*svg:width="([^"]*)"/g)].map((m) => m[1])
      const small = await open(file)
      small.ed.input.lastSel = at(pa)
      small.ed.resizeImage(0.5)
      await small.settle()
      const other = repeat ? ['1in'] : []
      expect(left((await check(small, await contentOf(file))).content).sort()).toEqual([...other, '36pt'].sort())
      const gone = await open(file)
      await opDelete(gone.ed, at(pa))
      expect(left((await gone.save()).content)).toEqual(other)
      await gone.undoAll()
      expect((await gone.save()).content).toBe(await contentOf(file))
    }
  })

  test('pictures of the page in cells: with a new column, in merged cells, given a look', async () => {
    const frame = (id: string) => `<draw:frame draw:name="${id}" text:anchor-type="page" text:anchor-page-number="1" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png" xlink:type="simple"/></draw:frame>`
    const cell = (x: string, attrs = '') => `<table:table-cell${attrs}>${x}</table:table-cell>`
    const table = (cells: string) => odtFile({ body: `<table:table table:name="T"><table:table-column table:number-columns-repeated="2"/><table:table-row table:number-rows-repeated="2">${cells}</table:table-row></table:table>${P('end')}`, files: { 'Pictures/a.png': PNG } })
    const count = (xml: string) => xml.match(/<draw:frame /g)?.length
    const repeated = await open(await table(cell(frame('F') + P(''), ' table:number-columns-repeated="2"')))
    repeated.ed.input.lastSel = { a: { pa: '0.0.1.1', o: 0 }, f: { pa: '0.0.1.1', o: 0 } }
    repeated.ed.tableOp('colRight')
    expect(count((await check(repeated, await contentOf(await table(cell(frame('F') + P(''), ' table:number-columns-repeated="2"'))))).content)).toBe(4)
    // (each cell its own, then both in one)
    const two = await table(cell(frame('A') + P('a')) + cell(frame('B') + P('b')))
    const merged = await open(two)
    merged.ed.input.lastSel = { a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.0.1.0', o: 0 } }
    merged.ed.mergeCells()
    const { content } = await merged.save()
    expect([...content.matchAll(/draw:name="(.)"/g)].map((m) => m[1]).sort()).toEqual(['A', 'A', 'B', 'B'])
    expect(merged.warnings).toEqual([])
    // (the paragraph that shows it is not one of the file: there are the two of each row, and the last)
    const aligned = await open(two)
    aligned.ed.setPara({ align: 'right' }, { align: 'right' }, { a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.0.0.0', o: 1 } })
    expect((await aligned.save()).content.match(/<text:p[ >]/g)?.length).toBe(5)
  })

  test('one of the page stays before the paragraph that shows it', async () => {
    const frame = '<draw:frame draw:name="F" text:anchor-type="page" text:anchor-page-number="1" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png" xlink:type="simple"/></draw:frame>'
    const file = await odtFile({ body: frame + P('A paragraph') + P('end'), files: { 'Pictures/a.png': PNG } })
    const d = await open(file)
    opEnter(d.ed, { a: { pa: '0', o: 2 }, f: { pa: '0', o: 2 } })
    expect((await check(d, await contentOf(file))).content).toContain(`${frame}${P('A')}${P(' paragraph').replace('> ', '><text:s/>')}`)
  })

  test('shapes with fills and paths, alone and in a group: kept as they are beside an edit, deleted alone (#1550)', async () => {
    const auto = `<style:style style:name="S" style:family="graphic"><style:graphic-properties draw:stroke="solid" draw:fill="bitmap" draw:fill-image-name="I"/></style:style><style:style style:name="O" style:family="graphic"><style:graphic-properties draw:stroke="solid" draw:fill="none"/></style:style>`
    const styles = STYLES.replace('<office:styles>', '<office:styles><draw:fill-image draw:name="I" xlink:href="Pictures/a.png" xlink:type="simple"/>')
    const heart = (n: number, style: string) => `<draw:custom-shape draw:name="s${n}" draw:style-name="${style}" text:anchor-type="as-char" svg:width="1in" svg:height="1in"><draw:enhanced-geometry svg:viewBox="0 0 10 10" draw:type="heart" draw:modifiers="1 2" draw:enhanced-path="M 0 0 L 5 $0 10 10 Z N"/></draw:custom-shape>`
    const group = `<draw:g text:anchor-type="as-char">${heart(2, 'S')}${heart(3, 'O')}</draw:g>`
    const file = await odtFile({ body: P(`one${heart(1, 'S')}!`) + P(`two${group}!`), auto, styles, files })
    const was = await contentOf(file)
    // the same bytes, unedited
    expect(await bytesOf((await (await open(file)).save()).blob)).toEqual(await bytesOf(file))
    // text beside them
    let d = await open(file)
    opInsert(d.ed, d.select('one', 0), 'x')
    opInsert(d.ed, d.select('two', 3), 'y')
    expect((await check(d, was)).content).toBe(was.replace('>one<', '>xone<').replace('>two<', '>twoy<'))
    // one of the group: the picture that fills it is still what a style shows
    d = await open(file)
    opDelete(d.ed, d.select('two', 3, 4))
    const out = await check(d, was)
    expect(out.content).toBe(was.replace(heart(2, 'S'), ''))
    expect(out.zip.has('Pictures/a.png')).toBe(true)
    // the one that is only an outline is there to be deleted as well
    d = await open(file)
    opDelete(d.ed, d.select('two', 4, 5))
    expect((await check(d, was)).content).toBe(was.replace(heart(3, 'O'), ''))
    // cut off with its paragraph's end
    d = await open(file)
    opEnter(d.ed, d.select('one', 3))
    expect((await check(d, was)).content).toContain(heart(1, 'S'))
  })

  test('another picture for a shape that is filled with one: said to be not written, another size is (#1550)', async () => {
    const auto = '<style:style style:name="S" style:family="graphic"><style:graphic-properties draw:fill="bitmap" draw:fill-image-name="I"/></style:style>'
    const styles = STYLES.replace('<office:styles>', '<office:styles><draw:fill-image draw:name="I" xlink:href="Pictures/a.png" xlink:type="simple"/>')
    const file = await odtFile({ body: P(`one<draw:rect draw:style-name="S" text:anchor-type="as-char" svg:width="1in" svg:height="1in"/>!`), auto, styles, files })
    let d = await open(file)
    d.select('one', 3, 4)
    await d.ed.replaceImage(new Blob([PNG.map((v, k) => (k === PNG.length - 1 ? v ^ 1 : v))], { type: 'image/png' }))
    await d.settle()
    expect((await d.save()).content).toBe(await contentOf(file))
    expect(d.warnings.join()).toContain('A change to a drawing could not be written')
    d = await open(file)
    d.select('one', 3, 4)
    d.ed.resizeImage(0.5)
    await d.settle()
    expect((await d.save()).content).toContain('svg:width="36pt" svg:height="36pt"')
    expect(d.warnings).toEqual([])
    // (the picture of a fill is not one that stands in the text)
    const run = rootEl(parseRaw('<w:r><w:drawing><wp:inline><wp:extent cx="12700" cy="25400"/><a:blipFill><a:blip r:embed="rId7"/></a:blipFill></wp:inline></w:drawing></w:r>'))!
    expect(drawingOf(run)).toMatchObject({ w: '1pt', h: '2pt', rid: undefined, fill: 'rId7' })
  })

  test('another size and description', async () => {
    const file = await rich()
    const d = await open(file)
    d.select('[img] picture', 0, 1)
    d.ed.resizeImage(0.5)
    await d.settle()
    const out = await check(d, await contentOf(file))
    expect(out.content).toMatch(/draw:name="Image1"[^>]*svg:width="36pt" svg:height="18pt"/)
    expect(out.content).toContain('<svg:title>T</svg:title><svg:desc>D</svg:desc>')
  })
})

describe('comments', () => {
  const author = { name: 'Zoë <b>' }
  const comment = (id: string, text: string): DocComment => ({ id, author, time: '2026-03-04T05:06:07Z', text })

  test('a new one', async () => {
    const file = await rich()
    const d = await open(file)
    d.select('Between lists', 0, 7)
    const range = d.ed.commentRange()!
    await d.client.call('comments.set', '2000000A', comment('2000000A', 'Two\nlines & more'))
    expect(d.ed.markComment('2000000A', range)).toBe(true)
    const out = await d.save()
    const now = out.content
    expect(now).toContain('<dc:creator>Zoë &lt;b&gt;</dc:creator>')
    expect(now).toContain('<text:p>Two</text:p><text:p>lines &amp; more</text:p></office:annotation>Between<office:annotation-end ')
    const again = await open(out.blob)
    expect((await again.client.call('comments.list')).map((c) => c.text)).toContain('Two\nlines & more')
  })

  test('one in a table that is not edited otherwise', async () => {
    const file = await simple(`<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell>${P('a<office:annotation><dc:creator>Bob</dc:creator><text:p>Old</text:p></office:annotation>b')}</table:table-cell></table:table-row></table:table>${P('end')}`)
    const d = await open(file)
    const [c] = await d.client.call('comments.list')
    await d.client.call('comments.set', c.id, { ...c, text: 'Changed' })
    expect((await d.save()).content).toContain('<text:p>Changed</text:p></office:annotation>b')
    await d.client.call('comments.set', c.id, null)
    expect((await d.save()).content).toContain('>ab</text:p>')
    await d.client.call('comments.set', c.id, c)
    expect((await d.save()).content).toBe(await contentOf(file))
  })

  test('one in an element that is kept as a whole: changed, resolved, deleted', async () => {
    const note = (ranged: boolean) => `<office:annotation${ranged ? ' office:name="n"' : ''}><dc:creator>Bob</dc:creator><text:p>Note</text:p></office:annotation>w${ranged ? '<office:annotation-end office:name="n"/>' : ''}`
    for (const ranged of [true, false])
      for (const cell of [true, false]) {
        const meta = P(`a<text:meta xml:id="m">b${note(ranged)}<text:s/>c</text:meta>d`)
        const file = await simple((cell ? `<table:table table:name="T"><table:table-column/><table:table-row><table:table-cell>${meta}</table:table-cell></table:table-row></table:table>` : meta) + P('end'))
        const before = await contentOf(file)
        const d = await open(file)
        const [c] = await d.client.call('comments.list')
        await d.client.call('comments.set', c.id, { ...c, text: 'Changed' })
        expect((await check(d, (await d.save()).content)).content.replace(/<(dc:date|meta:creator-initials)>.*?<\/\1>/g, '')).toBe(before.replace('<text:p>Note', '<text:p>Changed'))
        await d.client.call('comments.set', c.id, { ...c, done: true })
        expect((await d.save()).content).toContain('loext:resolved="true"')
        await d.client.call('comments.set', c.id, null)
        expect((await d.save()).content).toContain('<text:meta xml:id="m">bw<text:s/>c</text:meta>')
        await d.client.call('comments.set', c.id, c)
        expect((await d.save()).content).toBe(before)
        expect(d.warnings).toEqual([])
      }
  })

  test('one in a row that repeats: its paragraphs keep their ids once', async () => {
    const note = '<office:annotation office:name="n" xml:id="note"><dc:creator>Bob</dc:creator><text:p xml:id="pnote">Note</text:p></office:annotation>w<office:annotation-end office:name="n"/>'
    const file = await simple(`<table:table table:name="T"><table:table-column/><table:table-row table:number-rows-repeated="2"><table:table-cell>${P(note)}${P(`<text:meta xml:id="m">${note.replaceAll('"n"', '"k"').replaceAll('note"', 'k"')}</text:meta>`)}</table:table-cell></table:table-row></table:table>${P('end')}`)
    const d = await open(file)
    d.ed.input.lastSel = { a: { pa: '0.1.0.0', o: 0 }, f: { pa: '0.1.0.0', o: 0 } }
    d.ed.setCellShade('#00ff00')
    const { content } = await check(d, await contentOf(file))
    expect(content.match(/xml:id="pnote"/g)?.length).toBe(1)
    const names = [...content.matchAll(/<office:annotation [^>]*office:name="([^"]*)"/g)].map((m) => m[1])
    expect([names.length, new Set(names).size]).toEqual([4, 4])
    expect([...content.matchAll(/<office:annotation-end [^>]*office:name="([^"]*)"/g)].map((m) => m[1])).toEqual(names)
    expect(content.match(/<text:meta/g)?.length).toBe(2)
    expect(d.warnings).toEqual([])
  })

  test('one in a row that repeats, with a new row above: about the same words', async () => {
    const note = '<office:annotation office:name="n"><dc:creator>Bob</dc:creator><text:p>Note</text:p></office:annotation>w<office:annotation-end office:name="n"/>'
    const file = await simple(`<table:table table:name="T"><table:table-column/><table:table-row table:number-rows-repeated="2"><table:table-cell>${P('')}${P(`a ${note} b`)}</table:table-cell></table:table-row></table:table>${P('end')}`)
    const d = await open(file)
    d.ed.input.lastSel = { a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.0.0.0', o: 0 } }
    d.ed.tableOp('rowAbove')
    const { content } = await d.save()
    expect(content.match(/w<office:annotation-end /g)?.length).toBe(2)
  })

  test('each has a name of its own', async () => {
    const note = (name: string) => `<office:annotation office:name="${name}"><dc:creator>Bob</dc:creator><text:p>Note</text:p></office:annotation>word<office:annotation-end office:name="${name}"/>`
    const names = (xml: string, tag: string) => [...xml.matchAll(new RegExp(`<office:${tag} [^>]*office:name="([^"]*)"`, 'g'))].map((m) => m[1])
    // in a row that repeats
    const rows = await open(await simple(`<table:table table:name="T"><table:table-column/><table:table-row table:number-rows-repeated="2"><table:table-cell>${P(note('a'))}</table:table-cell></table:table-row></table:table>${P('end')}`))
    rows.select('word', 0)
    rows.ed.setCellShade('#00ff00')
    let { content } = await rows.save()
    expect(names(content, 'annotation').length).toBe(2)
    expect(new Set(names(content, 'annotation')).size).toBe(2)
    expect(names(content, 'annotation-end')).toEqual(names(content, 'annotation'))
    // a new one, where the file has the name it would be given
    const d = await open(await simple(P(note('__Annotation__oe_1')) + P('Two')))
    d.select('Two')
    const range = d.ed.commentRange()!
    await d.client.call('comments.set', '2000000A', comment('2000000A', 'New'))
    d.ed.markComment('2000000A', range)
    content = (await d.save()).content
    expect(new Set(names(content, 'annotation')).size).toBe(2)
    expect(names(content, 'annotation-end')).toEqual(names(content, 'annotation'))
  })

  test('one of the file: answered, resolved, changed, deleted', async () => {
    const file = await rich()
    const before = await contentOf(file)
    const d = await open(file)
    const [c, point] = await d.client.call('comments.list')
    await d.client.call('comments.set', c.id, { ...c, done: true })
    expect((await d.save()).content).toBe(before.replace('loext:resolved="false"', 'loext:resolved="true"'))
    await d.client.call('comments.set', c.id, { ...c, text: 'Changed' })
    let out = await d.save()
    expect(out.content).toContain('Changed</text:p></office:annotation>range of words<office:annotation-end')
    await d.client.call('comments.set', c.id, c)
    expect((await d.save()).content).toBe(before)
    await d.client.call('comments.set', '2000000B', { ...comment('2000000B', 'Reply'), parent: c.id })
    out = await d.save()
    expect(out.content).toContain('<text:p>Reply</text:p>')
    expect(d.warnings).toEqual(['Replies to comments are saved in the OpenDocument file as comments of their own'])
    await d.client.call('comments.set', '2000000B', null)
    await d.client.call('comments.set', point.id, null)
    out = await d.save()
    expect(out.content).not.toContain('<text:p>Point</text:p>')
    expect(out.content).toContain('here and a point comment.')
  })
})

describe('what an OpenDocument file has no place for', () => {
  test('page setup, headers and footers: refused before they are made', async () => {
    const d = await open(await rich())
    await expect(d.client.call('docx.page', { w: 400 })).rejects.toThrow('cannot be changed')
    await expect(d.client.call('docx.hf', { header: [], footer: [] } as never)).rejects.toThrow('cannot be changed')
    expect(d.warnings.length).toBe(2)
  })

  test('changes tracked in the editor: told when made, not saved until they are decided', async () => {
    const file = await simple(P('Some words'))
    const d = await open(file)
    d.ed.setTracking(true)
    opInsert(d.ed, d.select('Some', 4), ' more')
    await d.settle()
    expect(d.warnings.join()).toContain('Tracked changes cannot be saved')
    await expect(d.save()).rejects.toThrow('accept or reject')
    // the Word document can hold them
    expect(await (await zipOf(await d.client.call('save', 'docx'))).text('word/document.xml')).toContain('<w:ins ')
    d.ed.review(true, true)
    await d.settle()
    expect((await d.save()).content).toContain('>Some more words</text:p>')
  })

  test('a signature is of the file as it was', async () => {
    const signature = 'META-INF/documentsignatures.xml'
    const file = await odtFile({ body: P('Signed'), files: { [signature]: '<x/>' } })
    const d = await open(file)
    expect((await d.save()).zip.has(signature)).toBe(true)
    opInsert(d.ed, d.select('Signed', 6), '!')
    const out = await d.save()
    expect(out.zip.has(signature)).toBe(false)
    expect(out.manifest).not.toContain(signature)
    expect(d.warnings.join()).toContain('signature')
  })
})

describe('the option', () => {
  test('off: the document and the file saved are those of before', async () => {
    const file = fixture('sample.odt')
    const off = await open(file, {})
    expect(off.client.info.ext).toBeUndefined()
    const blob = await off.client.call('save')
    expect(blob.type).toContain('wordprocessingml')
    const document = await (await zipOf(blob)).text('word/document.xml')
    expect(document).not.toContain('oeo')
    // and it is what a file opened with it is edited as
    const on = await open(file)
    expect(on.st.blocks.map(plain)).toEqual(off.st.blocks.map(plain))
    const docx = await on.client.call('save', 'docx')
    expect(docx.type).toBe(blob.type)
    expect(await (await zipOf(docx)).text('word/document.xml')).not.toContain('oeo')
    expect((await open(docx, {}, 'a.docx')).st.blocks.map(plain)).toEqual((await open(blob, {}, 'a.docx')).st.blocks.map(plain))
  })

  test('a template and a flat file are saved as Word documents, without a word', async () => {
    for (const file of [await odtFile({ body: P('T'), mime: `${ODT}-template` }), new Blob([`<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:mimetype="${ODT}"><office:body><office:text><text:p>Flat</text:p></office:text></office:body></office:document>`])]) {
      const d = await open(file)
      expect(d.client.info).toMatchObject({ converted: 'odt' })
      expect(d.client.info.ext).toBeUndefined()
      expect((await d.client.call('save')).type).toContain('wordprocessingml')
      expect(d.warnings).toEqual([])
    }
  })

  test('spreadsheets and presentations are too, for now', async () => {
    for (const [name, type] of [['sample.ods', 'spreadsheetml'], ['sample.odp', 'presentationml']]) {
      const client = await DocumentClient.open(fixture(name), { worker: false, name, nativeOdf: true })
      clients.push(client)
      expect(client.info.ext).toBeUndefined()
      expect((await client.call('save')).type).toContain(type)
    }
  })

  test('a file that changes could not be put into is saved as a Word document, and that is told', async () => {
    const deep = '<text:span>'.repeat(80) + 'x' + '</text:span>'.repeat(80)
    const file = await simple(P(deep))
    const d = await open(file)
    expect(d.client.info.ext).toBeUndefined()
    expect(d.warnings.join()).toContain('saved as a Word document')
    // (the viewer listens right after its document view has asked for the document)
    const client = await DocumentClient.open(file, { worker: false, nativeOdf: true })
    clients.push(client)
    const reading = client.call('docx.start')
    const told: string[] = []
    client.on('warning', (w) => told.push(w.text))
    await reading
    expect(told).toEqual(d.warnings)
  })

  test('not in a room', async () => {
    const d = await open(await simple(P('x')))
    const transport = { connect() {}, send() {}, close() {} }
    expect(() => startCollab(d.client, { transport, room: 'r', user: { name: 'A' } })).toThrow('nativeOdf')
  })
})

test('text from the file is not taken for markup, nor marks for text', async () => {
  const file = await simple(P(' oeo:n="5" &lt;oeo:src oeo:n="1"/&gt; $&amp; $1 &amp;amp;') + P('Next'))
  const d = await open(file)
  opInsert(d.ed, d.select('Next', 4), '$& $1 $`')
  const out = await check(d, await contentOf(file))
  expect(out.content).toContain('Next$&amp; $1 $`</text:p>')
  const docx = await open(await d.client.call('save', 'docx'), {}, 'a.docx')
  expect(textOf(docx.st.blocks[0] as Paragraph)).toContain('oeo:n="5" <oeo:src oeo:n="1"/> $&')
})

test('the folders of the package stay in it', async () => {
  const zip = await zipOf(await simple(P('Text')))
  const files: Record<string, Uint8Array | [Uint8Array, { level: 0 }]> = { mimetype: [await zip.bytes('mimetype'), { level: 0 }], 'Configurations2/images/': new Uint8Array() }
  for (const e of zip.list()) files[e.name] ??= await zip.bytes(e.name)
  const d = await open(new Blob([zipSync(files) as BlobPart]))
  opInsert(d.ed, d.select('Text', 4), '!')
  const out = Object.keys(unzipSync(await bytesOf((await d.save()).blob)))
  expect(out).toEqual(Object.keys(files))
})

describe('what was written is looked at again', () => {
  const changed = async (file: Blob, name: string, ...swaps: [string, string][]) => {
    const files = unzipSync(await bytesOf(file))
    let xml = new TextDecoder().decode(files[name])
    for (const [a, b] of swaps) {
      expect(xml).toContain(a)
      xml = xml.replace(a, b)
    }
    return new Blob([zipSync({ ...files, [name]: new TextEncoder().encode(xml) }) as BlobPart])
  }
  const note = '<office:annotation><dc:creator>Bob</dc:creator><text:p>Note</text:p></office:annotation>'
  const frame = '<draw:frame text:anchor-type="page" text:anchor-page-number="1" svg:width="1in" svg:height="1in"><draw:image xlink:href="Pictures/a.png" xlink:type="simple"/></draw:frame>'

  test('text, looks, comments, pictures and cells that are others', async () => {
    const cell = (x: string) => `<table:table-cell>${x}</table:table-cell>`
    const file = await odtFile({
      body: `${frame}${P('One')}${P(`Two${note}`)}<table:table table:name="T"><table:table-column table:number-columns-repeated="2"/><table:table-row>${cell(P('a'))}${cell(P('b'))}</table:table-row></table:table>${P('end')}`,
      files: { 'Pictures/a.png': PNG },
    })
    const d = await open(file)
    const docx = await d.client.call('save', 'docx')
    expect(await differsAt(file, docx)).toBeUndefined()
    for (const [was, now, at] of [
      ['>One<', '>Ome<', 'One'],
      ['text:style-name="Standard">One', 'text:style-name="Text_20_body">One', 'One'],
      ['>Note<', '>Not<', 'Two'],
      [note, '', 'Two'],
      [frame, '', ''],
      ['svg:width="1in"', 'svg:width="2in"', ''],
      [cell(P('b')), cell(P('c')), 'b'],
      [P('end'), P('end') + P('more'), ''],
    ]) expect([now, await differsAt(await changed(file, 'content.xml', [was, now]), docx)]).toEqual([now, at])
  })

  test('what stands in which cell, letters of another case, and which field it is', async () => {
    const cell = (x: string) => `<table:table-cell>${x}</table:table-cell>`
    const row = (...x: string[]) => `<table:table-row>${x.map(cell).join('')}</table:table-row>`
    const auto = '<style:style style:name="Cap" style:family="text"><style:text-properties fo:text-transform="capitalize"/></style:style>'
    const at = async (body: string, was: string, now: string) => {
      const file = await simple(body, auto)
      const docx = await (await open(file)).client.call('save', 'docx')
      expect(await differsAt(file, docx)).toBeUndefined()
      return differsAt(await changed(file, 'content.xml', [was, now]), docx)
    }
    const table = (...rows: string[]) => `<table:table table:name="T"><table:table-column table:number-columns-repeated="2"/>${rows.join('')}</table:table>${P('end')}`
    expect(await at(table(row(P('100'), P(''))), row(P('100'), P('')), row(P(''), P('100')))).toBe('100')
    expect(await at(table(row(P('1'), P('')), row(P(''), P(''))), row(P('1'), P('')) + row(P(''), P('')), row(P(''), P('')) + row(P('1'), P('')))).toBe('1')
    expect(await at(table(row(P('a') + P(''), P('b'))), P('a') + P(''), P('a'))).toBeDefined()
    expect(await at(P('In Berlin'), 'Berlin', 'berlin')).toBe('In Berlin')
    const span = (x: string) => `<text:span text:style-name="Cap">${x}</text:span>`
    expect(await at(P(`from berlin ${span('to rome')}`), 'berlin', 'Berlin')).toBe('from berlin To Rome')
    expect(await at(P(`from berlin ${span('to rome')}`), 'to rome', 'to Rome')).toBeUndefined()
    const page = '<text:page-number text:select-page="current">1</text:page-number>'
    expect(await at(P(`Page ${page}`), page, '<text:page-count>1</text:page-count>')).toContain('Page')
  })

  test('a difference nothing else tells of is told', async () => {
    const file = await simple(P('One') + P('Two'))
    const d = await open(file)
    // (the writer asks for changes of the styles, not of what they all start from)
    const docx = await d.client.call('save', 'docx')
    const told: string[] = []
    const styles = new TextDecoder().decode(unzipSync(await bytesOf(docx))['word/styles.xml'])
    const size = /<w:docDefaults>.*?(<w:sz w:val="\d+"\/>)/s.exec(styles)![1]
    await docxToOdt(file, await changed(docx, 'word/styles.xml', [size, '<w:sz w:val="60"/>']), (x) => told.push(x))
    expect(told).toEqual(['The saved OpenDocument file may not show everything as it is here, first at “One”: save the document as DOCX too'])
  })

  test('text typed before a picture of the page: no difference', async () => {
    const d = await open(await rich())
    opInsert(d.ed, { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }, 'Q')
    await d.save()
    expect(d.warnings).toEqual([])
  })

  test('prefixes nothing declares, ids that are there twice', () => {
    expect(unsound('<a:x xmlns:a="u"><a:y b:c="1" xmlns:b="v"/><a:y xml:id="1"/></a:x>')).toBeUndefined()
    expect(unsound('<a:x xmlns:a="u"><a:y xmlns:b="v"/><b:y/></a:x>')).toBe('b:y')
    expect(unsound('<a:x xmlns:a="u"><a:y b:c="1"/></a:x>')).toBe('b:c')
    expect(unsound('<a:x xmlns:a="u" xml:id="1"><a:y xml:id="1"/></a:x>')).toBe('xml:id="1"')
    expect(unsound(`<a:x xmlns:a="u" xml:id="same"><a:y xml:id='same'/></a:x>`)).toBe('xml:id="same"')
    expect(unsound('<a:x xmlns:a="u" xml:id="same"><a:y xml:id = "s&#97;me"/></a:x>')).toBe('xml:id="same"')
  })
})

describe('links to headings', () => {
  test('the bookmarks made for them are not written into the file', async () => {
    const d = await open(await simple('<text:p><text:a xlink:type="simple" xlink:href="#Head|outline">go there</text:a></text:p><text:h text:outline-level="1">Head</text:h>'))
    const at = d.st.blocks.findIndex((b) => (b as Paragraph).runs.some((r) => r.t === 'text' && r.text === 'Head'))
    d.select('Head', 4)
    d.ed.insertText('!')
    await d.settle()
    expect(at).toBeGreaterThan(-1)
    const content = await (await zipOf((await d.save()).blob)).text('content.xml')
    expect(content).toContain('xlink:href="#Head|outline"')
    expect(content).not.toContain('text:bookmark')
  })
})

describe('links to headings, edited', () => {
  const link = (to: string) => `<text:a xlink:type="simple" xlink:href="#${to}">to ${to.split('|')[1]}</text:a>`
  const body =
    `<text:p>${link('Head|outline')} and ${link('Tail|outline')}</text:p><text:h text:outline-level="1">Head</text:h><text:p>between</text:p><text:h text:outline-level="1">Tail</text:h>`

  test('a heading with other words, or a link taken out, is not reported as lost', async () => {
    for (const edit of [(d: Doc) => opInsert(d.ed, d.select('Head', 4), '!'), (d: Doc) => opDelete(d.ed, d.select('to outline', 0, 'to outline and '.length))]) {
      const d = await open(await simple(body))
      await edit(d)
      const saved = await d.save()
      expect(d.warnings).toEqual([])
      expect(saved.content).toContain('xlink:href="#Tail|outline"')
    }
  })
})

describe('formula objects', () => {
  test('an edited paragraph keeps the formula as the file has it', async () => {
    const formula = '<draw:frame text:anchor-type="as-char" svg:width="1cm" svg:height="1cm"><draw:object><math:math xmlns:math="http://www.w3.org/1998/Math/MathML"><math:mi>q</math:mi></math:math></draw:object></draw:frame>'
    const d = await open(await simple(`<text:p>before ${formula} after</text:p>`))
    expect((d.st.blocks[0] as Paragraph).runs.some((r) => r.t === 'ref' && r.text === 'q')).toBe(true)
    d.select('before', 0, 6)
    d.ed.insertText('changed')
    await d.settle()
    const content = await (await zipOf((await d.save()).blob)).text('content.xml')
    expect(content).toContain('changed')
    expect(content).toContain('<draw:object><math:math')
  })
})
