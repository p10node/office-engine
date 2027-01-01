/** Content controls bound to a document property or to custom XML: the value counts, and what is typed is written there (#602) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { opDelete, opInsert } from '../src/react/edit/input'
import { docxToText } from '../src/react/file/text'
import type { Block, HeaderFooters, Table } from '../src/core/docx/types'
import { DocxDocument } from '../src/core/docx/parser'
import { saveDocx } from '../src/core/docx/writer'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'
import { clients, openBlob, p, run } from './docx-holds'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CORE = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
const ITEM = '{11111111-2222-3333-4444-555555555555}'
const CORE_ITEM = '{6C3C8BC8-F283-45AE-878A-BAB7291924A1}'

const control = (binding: string, content: string, pr = '<w:text/>') => `<w:sdt><w:sdtPr><w:id w:val="42"/>${binding}${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
const xmlBinding = (xpath: string, prefixes = '', id = ITEM) => `<w:dataBinding ${prefixes ? `w:prefixMappings="${prefixes}" ` : ''}w:xpath="${xpath}" w:storeItemID="${id}"/>`
const TITLE = xmlBinding('/ns1:coreProperties[1]/ns0:title[1]', `xmlns:ns0='http://purl.org/dc/elements/1.1/' xmlns:ns1='${CORE}' `, CORE_ITEM)
const CLIENT = xmlBinding('/data[1]/client[1]')

interface Values {
  title?: string
  data?: string
  parts?: DocxParts
}
/** a document with a title among its properties and a custom XML part */
const file = (body: string, { title = '<dc:title>Report 2025</dc:title>', data = '<data><client>North Ltd</client></data>', parts = {} }: Values = {}) =>
  bareDocx(body, {
    ...parts,
    files: {
      '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`,
      'docProps/core.xml': `<cp:coreProperties xmlns:cp="${CORE}" xmlns:dc="http://purl.org/dc/elements/1.1/">${title}</cp:coreProperties>`,
      'customXml/item1.xml': data,
      'customXml/itemProps1.xml': `<ds:datastoreItem ds:itemID="${ITEM}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
      'customXml/_rels/item1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/customXmlProps" Target="itemProps1.xml"/></Relationships>`,
      ...parts.files,
    },
    rels: `<Relationship Id="rIdX" Type="${R}/customXml" Target="../customXml/item1.xml"/>${parts.rels ?? ''}`,
    types: `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${parts.types ?? ''}`,
  })
const open = async (body: string, values?: Values) => {
  const x = await openBlob(await file(body, values))
  const saved = async () => {
    const blob = (await x.client.call('save')) as Blob
    const zip = await ZipArchive.open(new BlobSource(blob))
    const [core, item, doc] = await Promise.all(['docProps/core.xml', 'customXml/item1.xml', 'word/document.xml'].map((n) => zip.text(n)))
    return { blob, zip, title: /<dc:title[^>]*>([^<]*)</.exec(core)?.[1], core, item, body: doc }
  }
  return { ...x, saved, shown: () => docxToText(x.st.blocks).trimEnd() }
}

describe('a bound control shows its value (#602)', () => {
  test('of a property and of custom XML, whatever text the file left in it, in the look of that text', async () => {
    const x = await open(p(run('For '), control(CLIENT, run('Nobody', '<w:b/>') + run(' Ltd')), run('.')) + control(TITLE, p(run('Old title'))), { data: '<data><client>South &amp; Co</client></data>' })
    expect(x.shown()).toBe('For South & Co.\nReport 2025')
    expect(x.para().runs.map((r) => (r.t === 'text' ? [r.text, !!r.s.b] : r.t))).toEqual([['For ', false], ['South & Co', true], ['.', false]])
    // a file that is only opened is saved as it was
    expect((await x.saved()).body).toContain('Nobody')
  })

  test('in place of its prompt, in a table and a header', async () => {
    const header = wordPart('hdr', p(control(TITLE, run('Old'))))
    const x = await open(
      p(control(CLIENT, run('Click here', '<w:rStyle w:val="Prompt"/>'), '<w:showingPlcHdr/><w:text/>')) + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(control(CLIENT, run('Old')))}</w:tc></w:tr></w:tbl>` + p(run('end')),
      { parts: { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>', files: { 'word/header1.xml': header }, rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`, types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' } },
    )
    expect(x.shown()).toBe('North Ltd\nNorth Ltd\nend')
    const { headers } = (await x.client.call('docx.hf', {})) as { headers: HeaderFooters }
    expect(docxToText(headers.header!).trim()).toBe('Report 2025')
  })

  test('in a text box, in both forms the file has of it; what is typed beside the box leaves them', async () => {
    const inside = () => `<w:txbxContent>${p(control(CLIENT, run('Old')))}</w:txbxContent>`
    const box = `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="1270000" cy="635000"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx>${inside()}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox>${inside()}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`
    const x = await open(p(run('a '), box, run(' b')))
    const shape = x.para().runs.find((r) => r.t === 'box')
    expect(shape?.t === 'box' && docxToText(shape.blocks).trim()).toBe('North Ltd')
    await x.type('X', 0)
    const s = await x.saved()
    expect(s.body.match(/North Ltd/g)).toHaveLength(2)
    expect([s.body.includes('Old'), s.body.includes('Xa '), s.item]).toEqual([false, true, '<data><client>North Ltd</client></data>'])
  })

  test('with the names of a namespace, an attribute, the second of several, a text() at the end', async () => {
    const data = '<d xmlns="urn:x" xmlns:q="urn:q" kind="lease"><c>one</c><q:c>other</q:c><c>two</c></d>'
    const pre = "xmlns:a='urn:x' xmlns:b='urn:q'"
    const of = async (xpath: string, prefixes = pre) => (await open(p(control(xmlBinding(xpath, prefixes), run('Old'))), { data })).shown()
    expect(await of('/a:d[1]/a:c[2]')).toBe('two')
    expect(await of('/a:d/b:c')).toBe('other')
    expect(await of('/a:d[1]/@kind')).toBe('lease')
    expect(await of('/a:d[1]/a:c[1]/text()')).toBe('one')
    expect(await of('/z:d[1]/z:c[1]', '')).toBe('one')
    // no such place, one of another form, one that holds elements: the text stays
    for (const no of ['/d[1]/c[1]', '/a:d[1]/a:c[3]', '/a:d[1]', '//a:c', '/a:d/a:c[@x="1"]', '', '/', 'a:d', '/a:d[1]/a:c[999999999]']) expect(await of(no)).toBe('Old')
  })

  test('the text stays where the value is empty, the part is not there or is broken, or the control is no plain text', async () => {
    const x = (body: string, v?: Values) => open(body, v).then((d) => d.shown())
    expect(await x(p(control(CLIENT, run('Old'))), { data: '<data><client/></data>' })).toBe('Old')
    expect(await x(p(control(CLIENT, run('Old'))), { data: '<data><client>North' })).toBe('North')
    expect(await x(p(control(CLIENT, run('Old'))), { data: 'none' })).toBe('Old')
    expect(await x(p(control(xmlBinding('/data[1]/client[1]', '', '{0}'), run('Old'))))).toBe('Old')
    expect(await x(p(control(CLIENT, run('1 May'), '<w:date/>')))).toBe('1 May')
    expect(await x(p(control(CLIENT, run('Old'), '')))).toBe('Old')
  })

  test('around a table cell, or a row of one cell; in a link and in an insertion, which stay around it', async () => {
    const cell = (...paras: string[]) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paras.join('')}</w:tc>`
    const row = (inside: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${inside}</w:tbl>`
    const bold = run('Old', '<w:b/>')
    const cells = async (inside: string) => {
      const x = await open(row(inside) + p(run('end')))
      return (x.st.blocks[0] as Table).rows[0].cells.map((c) => docxToText(c.blocks).trim())
    }
    expect(await cells(`<w:tr>${control(CLIENT, cell(p(bold)))}${cell(p(run('b')))}</w:tr>`)).toEqual(['North Ltd', 'b'])
    expect(await cells(`<w:tr>${control(CLIENT, cell(p(bold), p(run('more'))))}</w:tr>`)).toEqual(['North Ltd'])
    expect(await cells(control(CLIENT, `<w:tr>${cell(p(bold))}</w:tr>`))).toEqual(['North Ltd'])
    // (around two cells it is no single value)
    expect(await cells(control(CLIENT, `<w:tr>${cell(p(bold))}${cell(p(run('b')))}</w:tr>`))).toEqual(['Old', 'b'])
    const x = await open(p(control(CLIENT, `<w:hyperlink r:id="rIdL">${bold}</w:hyperlink>`), run('|'), control(CLIENT, `<w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">${bold}</w:ins>`)), { parts: { rels: `<Relationship Id="rIdL" Type="${R}/hyperlink" Target="https://a.example/" TargetMode="External"/>` } })
    expect(x.para().runs.map((r) => r.t === 'text' && [r.text, !!r.s.b, r.href, r.tc?.k])).toEqual([['North Ltd', true, 'https://a.example/', undefined], ['|', false, undefined, undefined], ['North Ltd', true, undefined, 'ins']])
  })

  test('in a footnote', async () => {
    const x = await open(p(run('a'), '<w:r><w:footnoteReference w:id="1"/></w:r>'), { parts: {
      files: { 'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${p(control(CLIENT, run('Old')))}</w:footnote>`) },
      rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
      types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
    } })
    const { foot } = (await x.client.call('docx.notes')) as { foot: Map<string, Block[]> }
    expect(docxToText(foot.get('1')!)).toContain('North Ltd')
  })

  test('what is put in controls has a limit: the ones after it keep their text', async () => {
    const value = 'v'.repeat(100_000)
    const x = await open(p(control(CLIENT, run('Old'))).repeat(200) + p(run('end')), { data: `<data><client>${value}</client></data>` })
    const texts = x.st.blocks.map((_, i) => x.text(i))
    expect([texts.filter((t) => t === value).length, texts.filter((t) => t === 'Old').length]).toEqual([40, 160])
    // (those are no text that was typed)
    await x.type('X', 0, 0, 200)
    expect((await x.saved()).item).toBe(`<data><client>${value}</client></data>`)
  })

  test('a header the file names but does not have keeps nothing from opening', async () => {
    const x = await open(p(control(CLIENT, run('Old'))), { parts: { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>', rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>` } })
    expect(x.shown()).toBe('North Ltd')
  })

  test('a line break is one where the control takes several lines, else a space', async () => {
    const data = '<data><client>North\nLtd</client></data>'
    expect((await open(p(control(CLIENT, run('Old'))), { data })).shown()).toBe('North Ltd')
    expect((await open(p(control(CLIENT, run('Old'), '<w:text w:multiLine="1"/>')), { data })).text()).toBe('North\nLtd')
  })
})

describe('what is typed in a bound control is saved in its place (#602)', () => {
  const BODY = p(control(TITLE, run('Report 2025'))) + p(run('For '), control(CLIENT, run('North Ltd')), run(' only'))

  test('the case of the report: a title and a client', async () => {
    const x = await open(BODY)
    await x.over('2025', '2026', 0)
    await x.over('North', 'Northern & <Co>', 1)
    const s = await x.saved()
    expect(s.title).toBe('Report 2026')
    expect(s.item).toBe('<data><client>Northern &amp; &lt;Co&gt; Ltd</client></data>')
    expect((await openBlob(s.blob)).text(1)).toBe('For Northern & <Co> Ltd only')
    // taken back: the file has what it had
    x.ed.undo()
    x.ed.undo()
    await x.settle()
    const back = await x.saved()
    expect([back.title, back.item]).toEqual(['Report 2025', '<data><client>North Ltd</client></data>'])
  })

  test('only that: text typed elsewhere, or beside it, changes no value', async () => {
    const x = await open(BODY, { data: '<!-- a --><data><client><![CDATA[North Ltd]]></client> <b/></data>' })
    await x.type('X', x.end(1), x.end(1), 1)
    const s = await x.saved()
    expect(s.title).toBe('Report 2025')
    expect(s.item).toBe('<!-- a --><data><client><![CDATA[North Ltd]]></client> <b/></data>')
  })

  test('the other controls of the same value show it in the saved file, in the header too', async () => {
    const header = wordPart('hdr', p(control(TITLE, run('Report 2025'))))
    const x = await open(BODY + p(control(TITLE, run('Report 2025', '<w:b/>'))), {
      parts: { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>', files: { 'word/header1.xml': header }, rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`, types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' },
    })
    await x.over('2025', '2026', 2)
    const s = await x.saved()
    expect(s.title).toBe('Report 2026')
    expect(s.body.match(/Report 2026/g)).toHaveLength(2)
    expect(s.body).not.toContain('Report 2025')
    expect(await s.zip.text('word/header1.xml')).toContain('Report 2026')
  })

  test('a property the file does not have yet is added; an element of custom XML is not', async () => {
    const x = await open(BODY, { title: '', data: '<data/>' })
    await x.over('2025', '2026', 0)
    await x.over('North', 'South', 1)
    const s = await x.saved()
    expect(s.core).toContain('<dc:title>Report 2026</dc:title></cp:coreProperties>')
    expect(s.item).toBe('<data/>')
  })

  test('an attribute, a text that is all deleted, a tracked change', async () => {
    const data = '<data kind="a&amp;b"><client>North Ltd</client></data>'
    const x = await open(p(control(xmlBinding('/data[1]/@kind'), run('a&amp;b')), run('|'), control(CLIENT, run('North Ltd'))), { data })
    await x.over('a&b', 'c"d')
    x.ed.setTracking(true)
    await x.over('North', 'South')
    expect((await x.saved()).item).toBe('<data kind="c&quot;d"><client>South Ltd</client></data>')
    x.ed.setTracking(false)
    const y = await open(p(run('a'), control(CLIENT, run('North Ltd')), run('b')))
    await y.over('orth Ltd', '')
    await y.over('N', '')
    // (the control goes with its last character, and its value stays)
    const s = await y.saved()
    expect([s.body.includes('dataBinding'), s.item]).toEqual([false, '<data><client>North Ltd</client></data>'])
  })

  test('Enter in one: no text is lost; the second half is bound no more', async () => {
    // (also where the file gives its controls no id, and where what is before the caret is new)
    for (const noId of [false, true]) {
      const body = p(run('A '), control(CLIENT, run('North Ltd')), run(' B')) + p(control(CLIENT, run('North Ltd')))
      const x = await open(noId ? body.replaceAll('<w:id w:val="42"/>', '') : body)
      await x.enter(8)
      const s = await x.saved()
      expect(s.item).toBe('<data><client>North </client></data>')
      expect(s.body.match(/dataBinding/g)).toHaveLength(2)
      expect(s.body).not.toContain('oe-of')
      const again = await openBlob(s.blob)
      expect([again.text(0), again.text(1), again.text(2)]).toEqual(['A North ', 'Ltd B', 'North '])
      // typed on in both halves
      await x.type('!', 3, 3, 1)
      const t = await openBlob((await x.saved()).blob)
      expect([t.text(0), t.text(1)]).toEqual(['A North ', 'Ltd! B'])
    }
    const x = await open(p(run('A '), control(CLIENT, run('North Ltd')), run(' B')))
    await x.type('New', 3)
    await x.erase(2, 3)
    await x.enter(5)
    const s = await openBlob((await x.saved()).blob)
    expect([s.text(0), s.text(1)]).toEqual([x.text(0), x.text(1)])
  })

  test('where only tracked changes are taken, half of a value and a copy of a part are no values (#296)', async () => {
    const body = p(run('A '), control(CLIENT, run('North Ltd')), run(' B')) + p(control(CLIENT, run('North Ltd'))) + p(run('z'))
    const parts = { settings: '<w:documentProtection w:edit="trackedChanges" w:enforcement="1"/>' }
    const suggesting = async (values: Values = {}, text = body) => {
      const x = await open(text, { parts, ...values })
      x.ed.tracking = x.ed.tracksOnly = true
      return x
    }
    const bindings = (xml: string) => xml.match(/dataBinding/g)?.length
    // split by Enter: the other control and the value are as they were
    const x = await suggesting()
    await x.enter(8)
    const s = await x.saved()
    expect([s.item, bindings(s.body), (await openBlob(s.blob)).text(2)]).toEqual(['<data><client>North Ltd</client></data>', 1, 'North Ltd'])
    // a part copied
    const y = await suggesting()
    const data = new Map<string, string>()
    const clip = { files: [], setData: (k: string, v: string) => data.set(k, v), getData: (k: string) => data.get(k) ?? '' } as unknown as DataTransfer
    y.ed.copy({ a: { pa: '0', o: 2 }, f: { pa: '0', o: 7 } }, clip, false)
    y.ed.pasteRich({ a: { pa: '2', o: 0 }, f: { pa: '2', o: 0 } }, clip)
    const t = await y.saved()
    expect([t.item, bindings(t.body), (await openBlob(t.blob)).text(2)]).toEqual(['<data><client>North Ltd</client></data>', 2, 'Northz'])
    // typed in, over it or in one without a value: that is one
    for (const [value, a, b] of [['North Ltd', 7, 7], ['North Ltd', 2, 11], ['', 2, 2]] as const) {
      const z = await suggesting({ data: `<data><client>${value}</client></data>` }, value ? body : p(run('A '), control(CLIENT, run('Name'), '<w:showingPlcHdr/><w:text/>')))
      await z.type('New', a, value ? b : 6)
      expect((await z.saved()).item).toBe(`<data><client>${value.slice(0, a - 2)}New${value.slice(b - 2)}</client></data>`)
    }
  })

  test('Enter in one that stands around a paragraph: a line break in it, which its value has', async () => {
    for (const [pr, value] of [['<w:text/>', 'North  Ltd'], ['<w:text w:multiLine="1"/>', 'North \nLtd']]) {
      const x = await open(control(CLIENT, p(run('North Ltd')), pr) + p(run('z')))
      await x.enter(6)
      const s = await x.saved()
      expect(s.item).toBe(`<data><client>${value}</client></data>`)
      const again = await openBlob(s.blob)
      // (plain text is one paragraph: two in it are a file Word calls unreadable, #1214)
      expect([again.text(0), again.text(1)]).toEqual(['North \nLtd', 'z'])
    }
  })

  describe('copied and pasted', () => {
    const BODY = p(run('Dear ')) + p(run('A '), control(CLIENT, run('North ') + run('Ltd', '<w:b/>')), run(' B')) + p(run('Again '))
    const VALUE = '<data><client>North Ltd</client></data>'
    const clipboard = () => {
      const data = new Map<string, string>()
      return { files: [], setData: (k: string, v: string) => data.set(k, v), getData: (k: string) => data.get(k) ?? '' } as unknown as DataTransfer
    }
    type Doc = Awaited<ReturnType<typeof open>>
    /** puts [a, b) of the paragraph with the control at `o` of paragraph `i` */
    const take = async (x: Doc, a: number, b: number, to: [i: number, o: number][], cut = false) => {
      const clip = clipboard()
      x.ed.copy(x.sel(a, b, 1), clip, cut)
      await x.settle()
      for (const [i, o] of to) {
        x.ed.pasteRich(x.sel(o, o, i), clip)
        await x.settle()
      }
    }
    const texts = (x: { text(i: number): string }) => [x.text(0), x.text(1), x.text(2)]
    const bindings = (xml: string) => xml.match(/dataBinding/g)?.length
    /** what was saved shows what the page did; returns the value and how many controls are bound */
    const same = async (x: Doc) => {
      const s = await x.saved()
      expect(texts(await openBlob(s.blob))).toEqual(texts(x))
      return [s.item, bindings(s.body)]
    }

    for (const [where, to] of [['above it', [[0, 5]]], ['below it', [[2, 6]]], ['above and below it', [[0, 5], [2, 6]]], ['twice', [[0, 5], [0, 5]]]] as [string, [number, number][]][])
      test(`a part of one put ${where}: the control and its value stay as they are`, async () => {
        // (a part of its text, all of the first or of the last run of it, a part with text beside it)
        for (const [a, b] of [[2, 4], [2, 8], [8, 11], [5, 9], [0, 7], [8, 13]]) {
          const x = await open(BODY)
          await take(x, a, b, to)
          expect(await same(x)).toEqual([VALUE, 1])
          // (typed on, it is no value either)
          await x.type('ern', to[0][1] + b - a, to[0][1] + b - a, to[0][0])
          await x.type('!', to[0][1], to[0][1], to[0][0])
          expect(await same(x)).toEqual([VALUE, 1])
          // and what is typed in the control is its value
          await x.type('X', 3, 3, 1)
          expect(await same(x)).toEqual([VALUE.replace('North', 'NXorth'), 1])
          while (x.ed.canUndo) {
            x.ed.undo()
            await x.settle()
          }
          expect((await x.saved()).body).toContain(BODY)
        }
      })

    test('a part of one cut: its value is what is left; put back, all of it', async () => {
      for (const [a, b, left] of [[2, 8, 'Ltd'], [8, 11, 'North '], [4, 9, 'Notd']] as const) {
        const x = await open(BODY)
        await take(x, a, b, [[0, 5]], true)
        expect(await same(x)).toEqual([VALUE.replace('North Ltd', left), 1])
        const y = await open(BODY)
        await take(y, a, b, [[1, a]], true)
        expect(y.text(1)).toBe('A North Ltd B')
        expect(await same(y)).toEqual([VALUE, 1])
      }
    })

    test('two copies of a room save the same after a part of one was pasted', async () => {
      const hub = new CollabHub()
      const [a, b] = await Promise.all(
        ['a', 'b'].map(async (name) => {
          const x = await open(BODY)
          registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
          return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) }
        }),
      )
      const settle = async () => {
        for (let i = 0; i < 2000; i++) {
          await Bun.sleep(2)
          await Promise.all([a, b].map((c) => c.collab.session.idle()))
          if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && a.collab.session.rev === b.collab.session.rev) return
        }
        throw new Error('did not settle')
      }
      await settle()
      await take(a, 2, 8, [[0, 5], [2, 6]])
      await settle()
      // (typed on by the other)
      await b.type('ern', 10, 10, 0)
      await settle()
      expect(texts(b)).toEqual(['Dear Northern ', 'A North Ltd B', 'Again North '])
      const [s, t] = [await a.saved(), await b.saved()]
      expect(t.body).toBe(s.body)
      expect([await same(a), await same(b)]).toEqual([[VALUE, 1], [VALUE, 1]])
      for (const c of [a, b]) c.collab.close()
    })

    test('a part put in its own paragraph, before it or behind it, or with text typed beside it', async () => {
      for (const to of [[1, 0], [1, 13]] as [number, number][]) {
        const x = await open(BODY)
        await take(x, 2, 7, [to])
        expect(await same(x)).toEqual([VALUE, 1])
      }
      const x = await open(BODY)
      await take(x, 2, 7, [[0, 5]])
      await x.type('!', 0, 0, 1)
      expect(await same(x)).toEqual([VALUE, 1])
    })

    test('two that touch, and a list in another control: each is copied, cut and moved as it is', async () => {
      const list = '<w:dropDownList><w:listItem w:displayText="Yes" w:value="1"/><w:listItem w:displayText="No" w:value="0"/></w:dropDownList>'
      const tagged = (tag: string, inside: string, pr = '<w:text/>') => `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/>${pr}</w:sdtPr><w:sdtContent>${inside}</w:sdtContent></w:sdt>`
      const BESIDE = p(run('to')) + p(run('A '), control(CLIENT, run('North Ltd')), tagged('B', run('Hanoi')), run(' B')) + p(run('z'))
      const NESTED = p(run('to')) + p(run('A '), tagged('C', run('ab') + tagged('B', run('Yes'), list) + run('cd'), ''), run(' B')) + p(run('z'))
      for (const [body, a, b] of [[BESIDE, 11, 16], [NESTED, 4, 7]] as const)
        for (const how of ['copy', 'cut', 'drag']) {
          const x = await open(body)
          if (how === 'drag') {
            const clip = clipboard()
            expect(x.ed.carry(x.sel(a, b, 1), clip, false)).toBe(true)
            x.ed.pasteRich(x.sel(0), clip)
            opDelete(x.ed, x.sel(a, b, 1))
            await x.settle()
          } else await take(x, a, b, [[0, 0]], how === 'cut')
          const s = await x.saved()
          const text = body === BESIDE ? 'Hanoi' : 'Yes'
          expect(x.text(0)).toBe(`${text}to`)
          const [first] = s.body.split('</w:p>')
          expect(first).toMatch(new RegExp(`<w:tag w:val="B"/>.*${text}`))
          if (body === NESTED) expect(first).toContain('w:dropDownList')
          expect(s.body.match(/<w:tag w:val="B"\/>/g)).toHaveLength(how === 'copy' ? 2 : 1)
          expect(s.item).toBe(VALUE)
        }
      // a part of the one in the middle of the other: no text is lost, and the value stays
      const x = await open(BESIDE)
      await take(x, 2, 7, [[1, 13]])
      expect(x.text(1)).toBe('A North LtdHaNorthnoi B')
      expect(await same(x)).toEqual([VALUE, 1])
    })

    test('one moved with Track changes on: the text that stays is its value, not the struck one', async () => {
      for (const to of [[0, 5], [2, 6]] as [number, number][])
        for (const typed of [false, true]) {
          const x = await open(BODY)
          x.ed.tracking = true
          await take(x, 2, 11, [to], true)
          if (typed) await x.type('X', to[1] + 1, to[1] + 1, to[0])
          const [value, bound] = await same(x)
          expect([to, typed, value, bound]).toEqual([to, typed, typed ? VALUE.replace('North', 'NXorth') : VALUE, 1])
          // (the binding is on the one that was put in)
          const saved = (await x.saved()).body.split('</w:p>')
          expect(saved.map((s) => s.includes('dataBinding')).slice(0, 3)).toEqual([0, 1, 2].map((i) => i === to[0]))
        }
      // struck out, with a copy above it
      const x = await open(BODY)
      await take(x, 2, 11, [[0, 5]])
      x.ed.tracking = true
      await x.erase(2, 11, 1)
      expect(await same(x)).toEqual([VALUE, 1])
    })

    test('one that left its paragraph counts before a part of it that was put above', async () => {
      // Enter before it
      const x = await open(BODY)
      await x.enter(2, 1)
      expect(x.text(2)).toBe('North Ltd B')
      const clip = clipboard()
      x.ed.copy(x.sel(0, 6, 2), clip, false)
      await x.settle()
      x.ed.pasteRich(x.sel(5), clip)
      await x.settle()
      expect(texts(x)).toEqual(['Dear North ', 'A ', 'North Ltd B'])
      expect(await same(x)).toEqual([VALUE, 1])
      expect((await x.saved()).body.split('</w:p>')[2]).toContain('dataBinding')
    })

    test('a part put in it again belongs to it', async () => {
      const x = await open(BODY)
      await take(x, 2, 8, [[1, 11]])
      expect(x.text(1)).toBe('A North LtdNorth  B')
      expect(await same(x)).toEqual([VALUE.replace('Ltd', 'LtdNorth '), 1])
    })

    test('all of one is a second one of the same value', async () => {
      for (const [a, b] of [[2, 11], [0, 13]]) {
        const x = await open(BODY)
        await take(x, a, b, [[0, 5], [2, 6]])
        expect(await same(x)).toEqual([VALUE, 3])
        // typed in the copy: the one it was copied from counts, and the copy keeps its text
        const y = await open(BODY)
        await take(y, a, b, [[0, 5]])
        await y.type('X', 8 - a, 8 - a)
        const s = await y.saved()
        expect([s.item, bindings(s.body), (await openBlob(s.blob)).text(1)]).toEqual([VALUE, 1, 'A North Ltd B'])
        // typed in the one it was copied from: that is the value, wherever the copy is
        for (const to of [[0, 5], [2, 6]] as [number, number][]) {
          const z = await open(BODY)
          await take(z, a, b, [to])
          await z.type('X', 3, 3, 1)
          expect(await same(z)).toEqual([VALUE.replace('North', 'NXorth'), 1])
        }
      }
      const y = await open(BODY)
      await take(y, 2, 11, [[2, 6]], true)
      expect([...await same(y), y.text(2)]).toEqual([VALUE, 1, 'Again North Ltd'])
    })
  })

  test('two controls given different texts: the first one counts, the other keeps its text', async () => {
    const x = await open(p(control(CLIENT, run('North Ltd'))) + p(control(CLIENT, run('North Ltd'))) + p(control(CLIENT, run('North Ltd'))))
    await x.over('North', 'South', 0)
    await x.over('North', 'West', 1)
    const s = await x.saved()
    expect(s.item).toBe('<data><client>South Ltd</client></data>')
    const again = await openBlob(s.blob)
    expect([0, 1, 2].map((i) => again.text(i))).toEqual(['South Ltd', 'West Ltd', 'South Ltd'])
  })

  test('a text put in a control of a header is the one that shows and is saved', async () => {
    // (the dialog writes a header anew today; one that keeps its controls puts its XML in the part like this)
    const header = (title: string) => wordPart('hdr', p(control(TITLE, run(title)), run(' - '), control(CLIENT, run('Old'))))
    const pkg = async (blob: Blob) => new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
    const src = await pkg(await file(p(control(TITLE, run('Old title'))), {
      parts: { sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>', files: { 'word/header1.xml': header('Old title') }, rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`, types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' },
    }))
    const doc = await DocxDocument.open(src, 'word/document.xml')
    await doc.stream({ onMeta() {}, onBlocks() {} } as never)
    const shown = async () => docxToText((await doc.headerFooter('rIdH'))!).trim()
    expect(await shown()).toBe('Report 2025 - North Ltd')
    doc.pkg.setPart('word/header1.xml', header('Report 2030'))
    doc.markEdited()
    doc.sectTouched = true
    expect(await shown()).toBe('Report 2030 - North Ltd')
    const saved = await pkg(await saveDocx(doc))
    expect([/<dc:title>([^<]*)/.exec(await saved.text('docProps/core.xml'))?.[1], (await saved.text('word/document.xml')).includes('Report 2030')]).toEqual(['Report 2030', true])
    expect(await saved.text('word/header1.xml')).toContain('Report 2030')
    // (put back: it shows the value)
    doc.pkg.setPart('word/header1.xml', header('Old title'))
    expect(await shown()).toBe('Report 2025 - North Ltd')
  })

  test('many controls of a large part: opened and saved in reasonable time', async () => {
    const n = 4000
    const body = Array.from({ length: n }, (_, i) => p(control(xmlBinding(`/data[1]/row[${i + 1}]`), run('Old')))).join('')
    const from = performance.now()
    const x = await open(body, { data: `<data>${Array.from({ length: n }, (_, i) => `<row>r${i}</row>`).join('')}</data>` })
    expect(x.text(n - 1)).toBe(`r${n - 1}`)
    await x.over('r7', 'seven', 7)
    expect((await x.saved()).item).toContain('<row>r6</row><row>seven</row><row>r8</row>')
    expect(performance.now() - from).toBeLessThan(8000)
  })
})

test('thousands of controls without a content are gone through once, not once each', async () => {
  const f = await file(`<w:p>${'<w:sdt><w:sdtPr/></w:sdt>'.repeat(40_000)}${control(CLIENT, run('x'))}</w:p>`)
  const t = performance.now()
  const x = await openBlob(f)
  expect(performance.now() - t).toBeLessThan(5000)
  expect(docxToText(x.st.blocks)).toContain('North Ltd')
}, 60_000)

describe('text typed over a selection that ends right before a control is not in it (#602)', () => {
  const PLAIN = '<w:sdt><w:sdtPr><w:id w:val="8"/><w:text/></w:sdtPr><w:sdtContent>'
  const CONTROLS = { bound: (text: string) => control(CLIENT, text), 'not bound': (text: string) => `${PLAIN}${text}</w:sdtContent></w:sdt>` }
  /** `text` put over [`a` of block `i`, `b` of block `j`), and what the control and the paragraph hold then */
  const over = async (body: string, text: string, [i, a]: number[], [j, b]: number[]) => {
    const x = await open(body)
    const was = (await x.saved()).body
    const sel = { a: { pa: String(i), o: a }, f: { pa: String(j), o: b } }
    x.ed.input.lastSel = sel
    opInsert(x.ed, sel, text)
    await x.settle()
    const now = await x.saved()
    const words = (xml = '') => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1]).join('')
    const undone = async () => {
      x.ed.undo()
      await x.settle()
      expect((await x.saved()).body).toBe(was)
    }
    return { x, item: now.item, inside: words(/<w:sdtContent>([^]*?)<\/w:sdtContent>/.exec(now.body)?.[1]), text: x.text(i), body: now.body, undone }
  }
  const EMPTY = p()

  for (const [kind, ctl] of Object.entries(CONTROLS)) {
    test(`${kind}: from an empty paragraph above, or several`, async () => {
      for (const above of [1, 3])
        for (const text of ['T', 'To ']) {
          const d = await over(EMPTY.repeat(above) + p(run('For '), ctl(run('North Ltd', '<w:b/>'))) + p(run('End')), text, [0, 0], [above, 4])
          expect([d.text, d.inside]).toEqual([`${text}North Ltd`, 'North Ltd'])
          expect(d.item).toBe('<data><client>North Ltd</client></data>')
          // (the look of the empty paragraph, not that of the control)
          expect(d.x.para().runs.map((r) => (r.t === 'text' ? [r.text, !!r.s.b] : r.t))).toEqual([[text, false], ['North Ltd', true]])
          await d.undone()
        }
    })

    test(`${kind}: the control starts its paragraph`, async () => {
      // (all of what is selected are the paragraphs above: the last one stays, as after a triple click)
      const d = await over(EMPTY + EMPTY + p(ctl(run('North Ltd'))), 'To', [0, 0], [2, 0])
      expect([d.text, d.x.text(1), d.inside]).toEqual(['To', 'North Ltd', 'North Ltd'])
      await d.undone()
      const e = await over(EMPTY + p(ctl(run('North Ltd'))), 'To ', [0, 0], [1, 6])
      expect([e.text, e.inside]).toEqual(['To Ltd', 'Ltd'])
      await e.undone()
    })

    test(`${kind}: begun in the control, the text is in it as before`, async () => {
      const d = await over(p(run('For '), ctl(run('North Ltd'))) + EMPTY + p(run('End')), 'South', [0, 4], [1, 0])
      expect([d.text, d.inside]).toEqual(['For South', 'South'])
      const e = await over(p(run('For '), ctl(run('North Ltd'))) + p(run('End')), 'ern', [0, 9], [1, 3])
      expect([e.text, e.inside]).toEqual(['For Northern', 'Northern'])
    })
  }

  test('the text has the format of the empty paragraph it is typed in', async () => {
    const d = await over('<w:p><w:pPr><w:rPr><w:i/><w:sz w:val="40"/></w:rPr></w:pPr></w:p>' + p(run('For '), control(CLIENT, run('North Ltd', '<w:b/>'))), 'To ', [0, 0], [1, 4])
    expect(d.x.para().runs.map((r) => (r.t === 'text' ? [r.text, !!r.s.b, !!r.s.i, r.s.sz] : r.t))).toEqual([['To ', false, true, 20], ['North Ltd', true, false, expect.anything()]])
    expect(d.body).toMatch(/<w:r><w:rPr><w:i\/><w:iCs\/><w:sz w:val="40"\/><w:szCs w:val="40"\/><\/w:rPr><w:t xml:space="preserve">To <\/w:t><\/w:r><w:sdt>/)
  })
})
