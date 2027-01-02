/**
 * Accept all / Reject all: every tracked change of the file is decided, wherever it stands, what is left is a file
 * Word opens, the count told is that of the file, and one undo brings everything back.
 */
import { describe, expect, test } from 'bun:test'
import { MAY_CHANGE } from '../src/core/docx/changes'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, listParts, para, table, wordPart, type DocxParts } from './docx-builder'
import { caret, load, tableAt, textOf } from './docx-table-harness'
import { problems } from './docx-valid'

let id = 0
const by = (who = 'Ann') => `w:id="${++id}" w:author="${who}" w:date="2024-01-01T00:00:00Z"`
const ins = (t: string, who?: string) => `<w:ins ${by(who)}><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:ins>`
const del = (t: string, who?: string) => `<w:del ${by(who)}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del>`
const run = (t: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`
const p = (inside: string, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inside}</w:p>`
const mark = (k: 'ins' | 'del') => `<w:rPr><w:${k} ${by()}/></w:rPr>`
const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const cell = (inside: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${inside}</w:tc>`
const tbl = (...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join('')}</w:tbl>`

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
/** a document with these parts beside the body (`header1`: a `w:hdr`…) */
function beside(parts: Record<string, [root: string, xml: string]>): DocxParts {
  const kind = (name: string) => name.replace(/\d+$/, '')
  return {
    files: Object.fromEntries(Object.entries(parts).map(([name, [root, xml]]) => [`word/${name}.xml`, wordPart(root, xml)])),
    rels: Object.keys(parts).map((name) => `<Relationship Id="r-${name}" Type="${REL}/${kind(name)}" Target="${name}.xml"/>`).join(''),
    types: Object.keys(parts).map((name) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind(name)}+xml"/>`).join(''),
  }
}
const parts = async (blob: Blob) => {
  const zip = await ZipArchive.open(new BlobSource(blob))
  return async (path: string) => (await zip.text(path))!.replace(/^[^]*?<w:(?:body|hdr|ftr|footnotes|endnotes|comments)\b[^>]*>/, '').replace(/<w:sectPr>(?:(?!<w:sectPr>)[^])*<\/w:sectPr><\/w:body>[^]*$|<\/w:\w+>$/, '')
}
/** the text of WordprocessingML, a line for each paragraph */
const plain = (xml: string) => [...xml.matchAll(/<w:p\b[^>]*?\/>|<w:p\b[^]*?<\/w:p>/g)].map((m) => [...m[0].matchAll(/<w:(?:t|delText)\b[^>]*>([^<]*)</g)].map((t) => t[1]).join(''))

/** everything accepted / rejected, saved; undone, the file is what it was; redone, what it became */
async function decided(accept: boolean, body: string, more: DocxParts = {}, left = 0) {
  const d = await load(await bareDocx(body, more))
  const before = JSON.stringify(d.blocks)
  const told = await d.ed.reviewAll(accept)
  expect(told.left).toBe(left)
  const get = await parts(await d.save())
  const xml = await get('word/document.xml')
  const files = [xml, ...(await Promise.all(Object.keys(more.files ?? {}).map(get)))]
  if (!left) for (const x of files) expect(x).not.toMatch(MAY_CHANGE)
  // (a table of contents is one field over its paragraphs)
  for (const x of files) expect(problems(x).filter((s) => !/^field|instruction outside/.test(s))).toEqual([])
  expect(xml).not.toContain('oeGone')
  const shown = structuredClone(d.blocks)
  const again = await d.reopen()
  expect(again.blocks.map(textOf)).toEqual(shown.map(textOf))
  again.close()

  d.ed.undo()
  const back = await parts(await d.save())
  expect(plain(await back('word/document.xml'))).toEqual(plain(body))
  for (const path of Object.keys(more.files ?? {})) expect(await back(path)).toBe(await (await parts(await bareDocx(body, more)))(path))
  expect(JSON.parse(before).map(textOf)).toEqual(d.blocks.map(textOf))
  d.ed.redo()
  await d.settle()
  expect(await (await parts(await d.save()))('word/document.xml')).toBe(xml)
  expect(d.blocks.map(textOf)).toEqual(shown.map(textOf))
  const { ed } = d
  d.close()
  return { ...told, xml, get, blocks: shown, ed }
}

describe('changes beside the body', () => {
  const more = beside({
    header1: ['hdr', p(run('Head ') + ins('new') + del('old'))],
    footer1: ['ftr', p(del('Draft'), mark('del')) + p(run('Page'))],
    footnotes: ['footnotes', `<w:footnote w:id="1">${p(run('Note ') + ins('one'))}</w:footnote>`],
    endnotes: ['endnotes', `<w:endnote w:id="1">${p(run('End ') + del('two'))}</w:endnote>`],
    comments: ['comments', `<w:comment w:id="0" w:author="Ann">${p(run('See ') + ins('this') + del('that'))}</w:comment>`],
  })
  more.sectPr = '<w:headerReference w:type="default" r:id="r-header1"/><w:footerReference w:type="default" r:id="r-footer1"/><w:pgSz w:w="12240" w:h="15840"/>'
  const body = p(`<w:commentRangeStart w:id="0"/>${run('Text')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r>`)

  test('are accepted: header, footer, notes, comments', async () => {
    const { done, get } = await decided(true, body, more)
    expect(done).toBe(8)
    const texts = await Promise.all(['header1', 'footer1', 'footnotes', 'endnotes', 'comments'].map(async (n) => plain(await get(`word/${n}.xml`))))
    expect(texts).toEqual([['Head new'], ['Page'], ['Note one'], ['End '], ['See this']])
  })

  test('a bookmark in text that goes stays', async () => {
    const at = '<w:bookmarkStart w:id="7" w:name="here"/><w:bookmarkEnd w:id="7"/>'
    const { get } = await decided(true, para('a'), beside({ header1: ['hdr', p(run('Head') + `<w:del ${by()}>${at}<w:r><w:delText>gone</w:delText></w:r></w:del>`)] }))
    expect(await get('word/header1.xml')).toContain(at)
  })

  test('a comment written again since keeps its words', async () => {
    const d = await load(await bareDocx(p(`<w:commentRangeStart w:id="1"/>${run('x')}<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>`), beside({ comments: ['comments', `<w:comment w:id="1" w:author="Ann">${p(run('See ') + ins('this'))}</w:comment>`] })))
    const [c] = await d.client.call('comments.list')
    await d.client.call('comments.set', c.id, { ...c, text: 'Mine' })
    await d.ed.reviewAll(false)
    expect((await d.client.call('comments.list')).map((x) => x.text)).toEqual(['Mine'])
    d.close()
  })

  test('are rejected, and the page shows it', async () => {
    const { get, ed } = await decided(false, body, more)
    const texts = await Promise.all(['header1', 'footer1', 'footnotes', 'endnotes', 'comments'].map(async (n) => plain(await get(`word/${n}.xml`))))
    expect(texts).toEqual([['Head old'], ['Draft', 'Page'], ['Note '], ['End two'], ['See that']])
    expect(ed.hfNow?.headers.header?.map(textOf)).toEqual(['Head old'])
  })
})

describe('the notes as the downloads and the list of comments read them', () => {
  test('are what was decided, and what they were when it is undone', async () => {
    const more = beside({ footnotes: ['footnotes', `<w:footnote w:id="1">${p(run('Note ') + ins('one'))}</w:footnote>`] })
    const d = await load(await bareDocx(p(`${run('Text')}<w:r><w:footnoteReference w:id="1"/></w:r>`), more))
    const note = async () => (await d.client.call('docx.notes')).foot.get('1')?.map(textOf)
    expect(await note()).toEqual(['Note one'])
    await d.ed.reviewAll(false)
    expect(await note()).toEqual(['Note '])
    d.ed.undo()
    await d.settle()
    expect(await note()).toEqual(['Note one'])
    d.close()
  })
})

describe('a table of contents', () => {
  const toc = () =>
    p(fld('begin') + '<w:r><w:instrText>TOC</w:instrText></w:r>' + fld('separate') + ins('One')) +
    p(ins('Two') + run(' 2')) +
    p(del('Three'), mark('del')) +
    p(run('Four') + fld('end')) +
    p(run('After ') + ins('it'))

  test('its entries are accepted, one deleted with its mark goes', async () => {
    const { done, blocks, xml } = await decided(true, toc())
    expect(done).toBe(5)
    expect(plain(xml)).toEqual(['One', 'Two 2', 'Four', 'After it'])
    expect(blocks.map(textOf)).toEqual(['One', 'Two 2', 'Four', 'After it'])
    expect(blocks.slice(0, 3).every((b) => b.t === 'p' && b.ro)).toBe(true)
  })

  test('and rejected', async () => {
    const { xml } = await decided(false, toc())
    expect(plain(xml)).toEqual(['', ' 2', 'Three', 'Four', 'After '])
  })

  test('made anew: the entries put in and those deleted, the field whole either way', async () => {
    const body = p(fld('begin') + '<w:r><w:instrText>TOC</w:instrText></w:r>' + fld('separate') + ins('New 1'), mark('ins')) + p(ins('New 2'), mark('ins')) + p(del('Old 1'), mark('del')) + p(del('Old 2'), mark('del')) + p(fld('end')) + para('z')
    const yes = await decided(true, body)
    expect(plain(yes.xml)).toEqual(['New 1', 'New 2', '', 'z'])
    const no = await decided(false, body)
    expect(plain(no.xml)).toEqual(['Old 1', 'Old 2', '', 'z'])
    for (const { xml } of [yes, no]) expect(xml.match(/fldCharType="\w+"/g)).toEqual(['fldCharType="begin"', 'fldCharType="separate"', 'fldCharType="end"'])
  })

  test('in a content control', async () => {
    const { xml } = await decided(true, `<w:sdt><w:sdtPr/><w:sdtContent>${toc()}</w:sdtContent></w:sdt>${para('z')}`)
    expect(plain(xml)).toEqual(['One', 'Two 2', 'Four', 'After it', 'z'])
  })
})

describe('what stands between paragraphs, in cells and at the edge of what is edited', () => {
  const toc = (inside: string) => p(fld('begin') + '<w:r><w:instrText>TOC</w:instrText></w:r>' + fld('separate') + run('First')) + inside + p(run('Last') + fld('end'))
  const inserted = (...inside: string[]) => `<w:tr><w:trPr><w:ins ${by()}/></w:trPr>${inside.map((x) => cell(x)).join('')}</w:tr>`
  const one = (rows: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`

  test.each([true, false])('a row put in, in a table of contents, and one with such a table in it (accepted: %p)', async (accept) => {
    const row = one(`<w:tr>${cell(para('head'))}</w:tr>${inserted(p(ins('row'), mark('ins')))}`)
    const { xml } = await decided(accept, toc(row) + para('z'))
    expect(plain(xml)).toEqual(accept ? ['First', 'head', 'row', 'Last', 'z'] : ['First', 'head', 'Last', 'z'])
    const inCell = one(`<w:tr>${cell(para('head'))}</w:tr>${inserted(toc(p(ins('entry'), mark('ins'))) + para('end'))}`)
    expect(plain((await decided(accept, inCell + para('z'))).xml)).toEqual(accept ? ['head', 'First', 'entry', 'Last', 'end', 'z'] : ['head', 'z'])
  })

  test('the marks of moved text that stand between two paragraphs, or a paragraph and a table', async () => {
    const moved = (k: string, id: number) => `<w:move${k}RangeStart w:id="${id}" w:author="Ann" w:name="m"/>${p(`<w:move${k} ${by()}><w:r><w:t>moved</w:t></w:r></w:move${k}>`, `<w:rPr><w:move${k} ${by()}/></w:rPr>`)}<w:move${k}RangeEnd w:id="${id}"/>`
    expect(plain((await decided(true, moved('From', 901) + para('mid') + moved('To', 902) + tbl(cell(para('a')) + cell(para('b'))) + para('z'))).xml)).toEqual(['mid', 'moved', 'a', 'b', 'z'])
  })

  test('paragraphs of a table of contents in a cell that go with their marks', async () => {
    const body = tbl(cell(toc(p(del('Second'), mark('del')) + p(del('Third'), mark('del')) + p(run('Fourth'))) + para('end')) + cell(para('b'))) + para('z')
    expect(plain((await decided(true, body)).xml)).toEqual(['First', 'Fourth', 'Last', 'end', 'b', 'z'])
  })

  test('the last paragraph of a cell loses the change of its mark, and stays', async () => {
    const body = toc(one(`<w:tr>${cell(p(run('kept'), mark('del')) + p(del('gone'), mark('del')))}</w:tr>`)) + para('z')
    expect(plain((await decided(true, body)).xml)).toEqual(['First', 'kept', 'Last', 'z'])
  })

  test('the paragraph that keeps two tables apart stays', async () => {
    const t = () => one(`<w:tr>${cell(para('t'))}</w:tr>`)
    const { xml } = await decided(true, tbl(cell(t() + p(del('gone'), mark('del')) + t() + p(del('too'), mark('del')) + para('end')) + cell(para('b'))) + toc(t() + p(del('gone'), mark('del')) + t()) + para('z'))
    expect(plain(xml)).toEqual(['t', '', 't', 'end', 'b', 'First', 't', '', 't', 'Last', 'z'])
    const nested = tbl(cell(one(`<w:tr>${cell(t() + p(del('gone'), mark('del')) + t() + para('end'))}</w:tr>`) + para('c')) + cell(para('b'))) + para('z')
    expect(plain((await decided(true, nested)).xml)).toEqual(['t', '', 't', 'end', 'c', 'b', 'z'])
  })

  test('an entry deleted with its mark before one with a box, and before a paragraph that is edited', async () => {
    const box = `<w:r><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${p(ins('in'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const d = await load(await bareDocx(toc(p(run('Two'), mark('del')) + p(run('Three') + box)) + para('z')))
    const { left } = await d.ed.reviewAll(true)
    const xml = await d.xml()
    expect([left, plain(xml.replace(/^[^]*<w:body>/, ''))]).toEqual([0, ['First', 'TwoThreein', 'Last', 'z']])
    d.close()
    // (one of two boxes would have to move, and get another number)
    const both = await load(await bareDocx(toc(p(run('Two') + box, mark('del')) + p(run('Three') + box)) + para('z')))
    expect((await both.ed.reviewAll(true)).left).toBe(1)
    expect(plain((await both.xml()).replace(/^[^]*<w:body>/, ''))).toEqual(['First', 'Twoin', 'Threein', 'Last', 'z'])
    both.close()
    const e = await load(await bareDocx(p(fld('begin') + '<w:r><w:instrText>TOC</w:instrText></w:r>' + fld('separate') + run('First')) + p(run('Last') + fld('end'), mark('del')) + para('z')))
    expect((await e.ed.reviewAll(true)).left).toBe(1)
    expect(e.blocks.map(textOf)).toEqual(['First', 'Last', 'z'])
    e.close()
  })

  test('an entry with a box before one with none: the box stays where it is, in the look of the next one', async () => {
    const box = `<w:r><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${p(ins('in'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
    const [right, center, sect] = ['<w:jc w:val="right"/>', '<w:jc w:val="center"/>', '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>']
    for (const [pPr, left] of [[center, 0], ['', 0], [center + sect, 1]] as const) {
      const d = await load(await bareDocx(toc(p(run('Two') + box, right + mark('del')) + p(run('Three'), pPr)) + para('z')))
      expect((await d.ed.reviewAll(true)).left).toBe(left)
      const xml = (await d.xml()).replace(/^[^]*<w:body>/, '')
      expect(plain(xml)).toEqual(left ? ['First', 'Twoin', 'Three', 'Last', 'z'] : ['First', 'Twoin', 'Last', 'z'])
      expect([xml.includes(right), xml.includes(center), xml.includes('>Three<')]).toEqual([!!left, !!pPr, true])
      d.close()
    }
  })

  test('an entry that ends a section joins none after it, and one before it goes on in it', async () => {
    const sect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
    for (const [body, now] of [
      [p(run('Two'), mark('del') + sect) + p(run('Three')), ['First', 'Two', 'Three', 'Last', 'z']],
      [p(run('Two'), mark('del')) + p(run('Three'), sect), ['First', 'TwoThree', 'Last', 'z']],
      [p(del('Two'), mark('del')) + p(run('Three'), sect), ['First', 'Three', 'Last', 'z']],
    ] as const) {
      const d = await load(await bareDocx(toc(body) + para('z')))
      await d.ed.reviewAll(true)
      const xml = await d.xml()
      expect(plain(xml.replace(/^[^]*<w:body>/, ''))).toEqual([...now])
      expect(xml.match(/<w:sectPr>/g)).toHaveLength(2)
      d.close()
    }
  })

  test('Enter in a paragraph made a list item as a change', async () => {
    const list = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
    for (const accept of [true, false]) {
      const d = await load(await bareDocx(p(run('item'), `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:ins ${by()}/></w:numPr>`) + para('z'), list))
      opEnter(d.ed, caret('0', 2))
      expect((await d.ed.reviewAll(accept)).left).toBe(0)
      expect(await d.xml()).not.toMatch(MAY_CHANGE)
      d.close()
    }
  })

  test('two thousand tables with a row put in', async () => {
    const d = await load(await bareDocx((one(`<w:tr>${cell(para('head'))}</w:tr>${inserted(p(ins('row'), mark('ins')))}`) + para('-')).repeat(2000)))
    expect((await d.ed.reviewAll(true)).left).toBe(0)
    await d.settle()
    d.ed.undo()
    await d.settle()
    d.ed.redo()
    await d.settle()
    expect(d.ed.changeCount()).toBe(0)
    d.close()
  }, 5000)
})

describe('a table in a cell', () => {
  const inner = (rows: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>${rows}</w:tbl>`
  const row = (inside: string, trPr = '') => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cell(inside)}</w:tr>`
  const nestedIn = (b: unknown) => (b as Table).rows[0].cells[0].blocks.find((x): x is Table => x.t === 'tbl')!
  const texts = (t: Table) => t.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('|')).join())

  test('its text and its rows', async () => {
    const body = tbl(cell(inner(row(p(ins('n') + del('o'))) + row(p(run('gone')), `<w:del ${by()}/>`) + row(p(run('stays')))) + p(ins('x'))) + cell(para('b'))) + para('z')
    const yes = await decided(true, body)
    expect(yes.done).toBe(4)
    expect(plain(yes.xml)).toEqual(['n', 'stays', 'x', 'b', 'z'])
    expect(texts(nestedIn(yes.blocks[0]))).toEqual(['n', 'stays'])
    const no = await decided(false, body)
    expect(plain(no.xml)).toEqual(['o', 'gone', 'stays', '', 'b', 'z'])
  })

  test('all its rows gone: the table goes, the cell keeps its paragraph', async () => {
    const body = tbl(cell(inner(row(p(del('a')), `<w:del ${by()}/>`)) + para('after')) + cell(para('b'))) + para('z') + p(ins('later'))
    const { xml } = await decided(true, body)
    expect(xml.match(/<w:tbl>/g)).toHaveLength(1)
    expect(plain(xml)).toEqual(['after', 'b', 'z', 'later'])
  })

  test('also where the table around it was changed here', async () => {
    const d = await load(await bareDocx(tbl(cell(inner(row(p(ins('n') + del('o'))))+ para('')) + cell(para('b'))) + para('z')))
    d.ed.input.sel = () => caret('0.0.1.0')
    d.ed.tableOp('rowBelow')
    expect(await d.ed.reviewAll(true)).toEqual({ done: 2, left: 0 })
    expect(plain((await d.xml())!)).toEqual(['n', '', 'b', '', '', 'z'])
    d.close()
  })
})

describe('rows and cells', () => {
  const rows = (k: 'ins' | 'del') => table([['a', 'b'], ['c', 'd'], ['e', 'f']], { trPr: (r) => (r === 1 ? `<w:${k} ${by()}/>` : '') }) + para('z')
  const grid = (b: unknown) => (b as Table).rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('|')).join())

  test.each([['ins', false], ['del', true]] as const)('a row (%s) that goes', async (k, accept) => {
    const { done, blocks, xml } = await decided(accept, rows(k))
    expect(done).toBe(1)
    expect(grid(blocks[0])).toEqual(['a,b', 'e,f'])
    expect(xml.match(/<w:tr>/g)).toHaveLength(2)
  })

  test.each([['ins', true], ['del', false]] as const)('a row (%s) that stays', async (k, accept) => {
    const { blocks, xml } = await decided(accept, rows(k))
    expect(grid(blocks[0])).toEqual(['a,b', 'c,d', 'e,f'])
    expect(xml.match(/<w:tr>/g)).toHaveLength(3)
  })

  test('every row: the table goes, and a document is not left without a paragraph', async () => {
    const all = table([['a'], ['b']], { trPr: () => `<w:del ${by()}/>` })
    expect((await decided(true, para('x') + all + para('z'))).blocks.map(textOf)).toEqual(['x', 'z'])
    const { blocks, xml } = await decided(true, all)
    expect(blocks.map((b) => b.t)).toEqual(['p'])
    expect(plain(xml)).toEqual([''])
  })

  test('a merged cell that starts in a row that goes begins in the next one', async () => {
    const body = tbl(cell(para('m'), '<w:vMerge w:val="restart"/>') + cell(para('1')), cell(para(''), '<w:vMerge/>') + cell(para('2')), cell(para('')) + cell(para('3'))).replace('<w:tr>', `<w:tr><w:trPr><w:del ${by()}/></w:trPr>`) + para('z')
    const { blocks } = await decided(true, body)
    expect(grid(blocks[0])).toEqual(['m,2', ',3'])
  })

  test('a column put in or deleted', async () => {
    const col = (k: string) => table([['a', 'b'], ['c', 'd']], { tcPr: (_, c) => (c ? `<w:${k} ${by()}/>` : '') }) + para('z')
    for (const [k, accept, now] of [['cellIns', true, ['a,b', 'c,d']], ['cellIns', false, ['a', 'c']], ['cellDel', true, ['a', 'c']], ['cellDel', false, ['a,b', 'c,d']]] as const) {
      const { blocks, xml } = await decided(accept, col(k))
      expect(grid(blocks[0])).toEqual([...now])
      expect(xml.match(/<w:gridCol /g)).toHaveLength(now[0].length === 1 ? 1 : 2)
    }
  })

  test('a merged cell of a table that is not edited goes on in the row after the one that goes', async () => {
    const row = (k: string, v: string, inside: string) => `<w:tr>${k ? `<w:trPr><w:${k} ${by()}/></w:trPr>` : ''}${cell(para(inside), v && `<w:vMerge${v}/>`)}${cell(para('x'))}</w:tr>`
    const inner = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>${row('del', ' w:val="restart"', 'a')}${row('', '', 'b').replace('<w:tcPr></w:tcPr>', '<w:tcPr><w:vMerge/></w:tcPr>')}${row('', '', 'c').replace('<w:tcPr></w:tcPr>', '<w:tcPr><w:vMerge/></w:tcPr>')}</w:tbl>`
    const { xml } = await decided(true, tbl(cell(inner + para('end')) + cell(para('y'))) + para('z'))
    expect(xml.match(/<w:vMerge[^>]*>/g)).toEqual(['<w:vMerge w:val="restart"/>', '<w:vMerge/>'])
  })

  test('cells merged down as a change in a table that is not edited, the first one deleted; and in one written again before', async () => {
    const vm = (v: string, inside: string, tr = '') => `<w:tr>${tr}${cell(para(inside), `<w:cellMerge ${by()} w:vMerge="${v}"/>`)}${cell(para('x'))}</w:tr>`
    const rows = (first: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid>${vm('rest', 'a', first)}${vm('cont', '')}${vm('cont', '')}</w:tbl>`
    const { xml } = await decided(true, tbl(cell(rows(`<w:trPr><w:del ${by()}/></w:trPr>`) + para('end')) + cell(para('y'))) + para('z'))
    expect(xml.match(/<w:vMerge[^>]*>/g)).toEqual(['<w:vMerge w:val="restart"/>', '<w:vMerge/>'])
    const d = await load(await bareDocx(rows('') + para('z')))
    d.ed.input.lastSel = caret('0.0.1.0')
    d.ed.tableOp('rowAbove')
    expect((d.blocks[0] as Table).rows.map((r) => r.cells.map((c) => c.rowSpan))).toEqual([[1, 1], [3, 1], [1], [1]])
    const back = await d.reopen()
    expect((back.blocks[0] as Table).rows.map((r) => r.cells.map((c) => c.rowSpan))).toEqual([[1, 1], [3, 1], [1], [1]])
    back.close()
    d.close()
  })

  test('cells merged down as a change, or taken apart', async () => {
    const merged = tbl(cell(para('a')) + cell(para('b'), `<w:cellMerge ${by()} w:vMerge="rest"/>`), cell(para('c')) + cell(para('d'), `<w:cellMerge ${by()} w:vMerge="cont"/>`)) + para('z')
    const split = tbl(cell(para('a')) + cell(para('b'), `<w:cellMerge ${by()} w:vMergeOrig="rest"/>`), cell(para('c')) + cell(para('d'), `<w:cellMerge ${by()} w:vMergeOrig="cont"/>`)) + para('z')
    for (const [body, accept, one] of [[merged, true, true], [merged, false, false], [split, true, false], [split, false, true]] as const) {
      const { blocks, xml } = await decided(accept, body)
      expect(xml.match(/<w:vMerge[^>]*>/g)).toEqual(one ? ['<w:vMerge w:val="restart"/>', '<w:vMerge/>'] : null)
      expect((blocks[0] as Table).rows.map((r) => r.cells.map((c) => [textOf(c.blocks[0]), c.rowSpan]))).toEqual(one ? [[['a', 1], ['b', 2]], [['c', 1]]] : [[['a', 1], ['b', 1]], [['c', 1], ['d', 1]]])
    }
    // (a file that says how the cell is merged now beside the change)
    const both = (now: string, change: string) => cell(para('x'), `<w:vMerge${now && ` w:val="${now}"`}/><w:cellMerge ${by()} ${change}/>`)
    const mixed = tbl(cell(para('a')) + both('restart', 'w:vMerge="rest"'), cell(para('c')) + both('', 'w:vMerge="cont"')) + para('z')
    for (const [body, accept, one] of [[mixed, true, true], [mixed, false, false]] as const)
      expect((await decided(accept, body)).xml.match(/<w:vMerge[^>]*>/g)).toEqual(one ? ['<w:vMerge w:val="restart"/>', '<w:vMerge/>'] : null)
    // the table written again: what the cell merged into another holds is still there to be brought back
    const d = await load(await bareDocx(merged))
    d.ed.input.lastSel = caret('0.0.0.0')
    d.ed.tableOp('colLeft')
    await d.settle()
    expect(await d.xml()).toMatch(/w:vMerge="cont"\/>(?:(?!<w:tc>)[^])*>d</)
    d.close()
  })
})

describe('a change with nothing to see in it', () => {
  const bm = ['<w:bookmarkStart w:id="7" w:name="here"/>', '<w:bookmarkEnd w:id="7"/>']
  const cm = ['<w:commentRangeStart w:id="1"/>', '<w:commentRangeEnd w:id="1"/>', '<w:r><w:commentReference w:id="1"/></w:r>']
  const empty = '<w:r><w:rPr><w:b/></w:rPr></w:r>'
  const note = beside({ comments: ['comments', `<w:comment w:id="1" w:author="Ann">${para('See')}</w:comment>`] })
  const wrap = (k: string, inside: string) => `<w:${k} ${by()}>${inside}</w:${k}>`
  /** `inside` a change between two words, in the body and in a cell: what stands between the words once it is decided */
  const between = async (k: string, accept: boolean, inside: string, after = '') => {
    const at = p(run('one') + wrap(k, inside) + after + run('two'))
    const get: string[] = []
    for (const body of [at + para('z'), tbl(cell(at) + cell(para('x'))) + para('z')]) {
      const d = await load(await bareDocx(body, note))
      const was = await d.xml()
      expect(await d.ed.reviewAll(accept)).toEqual({ done: 1, left: 0 })
      const xml = await d.xml()
      expect(xml).not.toMatch(MAY_CHANGE)
      expect(xml).not.toContain('oeGone')
      get.push(/one<\/w:t><\/w:r>([^]*?)<w:r><w:t[^>]*>two/.exec(xml)![1])
      expect(await d.ed.reviewAll(accept)).toEqual({ done: 0, left: 0 })
      d.ed.undo()
      await d.settle()
      expect(await d.xml()).toBe(was)
      d.ed.redo()
      await d.settle()
      expect(await d.xml()).toBe(xml)
      d.close()
    }
    expect(get[1]).toBe(get[0])
    return get[0]
  }

  test('is decided: an empty run, nothing at all, a mark of the spelling or of the pages', async () => {
    for (const inside of [empty, '', '<w:proofErr w:type="spellStart"/>', '<w:r><w:lastRenderedPageBreak/></w:r>', wrap('del', empty)])
      for (const k of ['ins', 'moveTo', 'del', 'moveFrom']) {
        if (inside.includes('w:del')) continue
        const goes = k === 'del' || k === 'moveFrom'
        expect(await between(k, goes, inside)).toBe('')
        expect(await between(k, !goes, inside)).toBe(inside)
      }
  })

  test('a bookmark in it stays, or goes whole; one that ends outside stays', async () => {
    expect(await between('ins', true, bm.join(''))).toBe(bm.join(''))
    expect(await between('del', false, bm.join(''))).toBe(bm.join(''))
    expect(await between('ins', false, bm.join(empty))).toBe('')
    expect(await between('del', true, bm.join(''))).toBe('')
    for (const accept of [true, false]) expect(await between('ins', accept, bm[0], bm[1])).toBe(bm.join(''))
  })

  test('a comment in it stays, or goes whole', async () => {
    expect(await between('ins', true, cm.join(''))).toBe(cm.join(''))
    expect(await between('ins', false, cm.join(''))).toBe('')
    expect(await between('ins', false, cm[0] + cm[1], cm[2])).toBe(cm.join(''))
    expect(await between('ins', false, cm[0], cm[1] + cm[2])).toBe(cm.join(''))
    expect(await between('ins', false, cm[2], cm[0] + cm[1])).toBe(cm[2] + cm[0] + cm[1])
  })

  test('the text after it is still that of its own run', async () => {
    const d = await load(await bareDocx(p(run('one') + wrap('del', empty + empty) + wrap('ins', wrap('del', empty)) + run('two', '<w:lang w:val="fr-FR"/>') + run('three', '<w:lang w:val="de-DE"/>')) + para('z')))
    // (also in a paragraph typed in before)
    opInsert(d.ed, caret('0', 0), 'X')
    await d.settle()
    await d.ed.reviewAll(true)
    opInsert(d.ed, caret('0', 12), 'X')
    expect(await d.xml()).toMatch(/Xone<\/w:t><\/w:r><w:r><w:rPr><w:lang w:val="fr-FR"\/><\/w:rPr><w:t[^>]*>two<\/w:t><\/w:r><w:r><w:rPr><w:lang w:val="de-DE"\/><\/w:rPr><w:t[^>]*>threeX</)
    d.close()
  })

  test('hidden, or in a page number, it is counted once', async () => {
    const hidden = '<w:r><w:rPr><w:vanish/></w:rPr></w:r>'
    const page = fld('begin') + '<w:r><w:instrText>PAGE</w:instrText></w:r>' + fld('separate') + wrap('ins', empty) + run('1') + fld('end')
    // (a field and an equation are there, whatever is in them)
    const field = wrap('ins', '<w:fldSimple w:instr=" PAGE "><w:r/></w:fldSimple>')
    const math = wrap('ins', '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r/></m:oMath>')
    for (const inside of [wrap('ins', hidden), page, field, math]) {
      const d = await load(await bareDocx(p(run('one') + inside + run('two')) + para('z')))
      expect(await d.ed.reviewAll(true)).toEqual({ done: 1, left: 0 })
      expect(await d.xml()).not.toMatch(MAY_CHANGE)
      d.close()
    }
  })

  test('in a paragraph typed in since, Undo leaves the bookmark where it was', async () => {
    const d = await load(await bareDocx(p(run('one') + wrap('ins', bm.join('')) + run('two')) + para('z')))
    opInsert(d.ed, caret('0', 0), 'X')
    const was = await d.xml()
    await d.ed.reviewAll(false)
    expect(await d.xml()).not.toContain('bookmark')
    d.ed.undo()
    await d.settle()
    expect(await d.xml()).toBe(was)
    d.close()
  })
})

test('taken back by one and decided by another, it is not decided the first way again over that', async () => {
  const body = tbl(cell(tbl(cell(p(ins('new') + del('old'))) + cell(para('b'))) + para('c')) + cell(para('d'))) + para('z')
  const d = await load(await bareDocx(body, beside({ header1: ['hdr', p(ins('new') + del('old'))], comments: ['comments', `<w:comment w:id="1" w:author="Ann">${p(ins('new') + del('old'))}</w:comment>`] })))
  const settle = (key: string, accept: boolean | null, same = false) => d.client.call('docx.settle', key, accept, same)
  await settle('one', true)
  await settle('one', null)
  await settle('two', false)
  await settle('one', true, true)
  expect((await d.client.call('comments.list')).map((x) => x.text)).toEqual(['old'])
  const get = await parts(await d.save())
  for (const path of ['document', 'header1', 'comments']) {
    expect(await get(`word/${path}.xml`)).toContain('old')
    expect(await get(`word/${path}.xml`)).not.toContain('new')
  }
  d.close()
})

describe('changes of format', () => {
  const change = (name: string, was: string) => `<w:${name}Change ${by()}><w:${name}>${was}</w:${name}></w:${name}Change>`
  const body = () =>
    p(run('look', `<w:b/>${change('rPr', '<w:i/>')}`) + run(' and more', `<w:b/>${change('rPr', '')}`)) +
    p(run('centred'), `<w:jc w:val="center"/>${change('pPr', '<w:jc w:val="right"/>')}`) +
    `<w:tbl><w:tblPr><w:jc w:val="center"/>${change('tblPr', '')}</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="900"/>${change('trPr', '')}</w:trPr>${cell(para('c'), `<w:shd w:val="clear" w:fill="FF0000"/>${change('tcPr', '')}`)}</w:tr></w:tbl>` +
    para('z')

  test('accepted, they are the format', async () => {
    const { xml, done, blocks } = await decided(true, body())
    expect(done).toBe(5)
    expect(xml).toContain('<w:rPr><w:b/></w:rPr>')
    expect(xml).toContain('<w:jc w:val="center"/>')
    expect(xml).toContain('<w:trHeight w:val="900"/>')
    expect((blocks[2] as Table).align).toBe('center')
  })

  test('rejected, the format before is back, on the page too', async () => {
    const { xml, blocks } = await decided(false, body())
    expect(xml).toContain('<w:rPr><w:i/></w:rPr>')
    expect(xml).toContain('<w:jc w:val="right"/>')
    expect(xml).not.toMatch(/<w:b\/>|trHeight|FF0000|"center"/)
    const [a, b, t] = blocks
    expect(a.t === 'p' && a.runs[0].t === 'text' && [a.runs[0].s.b, a.runs[0].s.i]).toEqual([undefined, true])
    expect(b.t === 'p' && b.ps.align).toBe('right')
    expect([(t as Table).align, (t as Table).rows[0].h, (t as Table).rows[0].cells[0].shd]).toEqual([undefined, undefined, undefined])
  })

  test('in text that was edited, split and joined here', async () => {
    const d = await load(await bareDocx(body()))
    d.ed.replace(['0', '1'], [{ ...(d.blocks[1] as any), runs: [...(d.blocks[0] as any).runs, ...(d.blocks[1] as any).runs], edited: true }], caret('0'))
    expect((await d.ed.reviewAll(true)).left).toBe(0)
    expect(await d.xml()).not.toMatch(MAY_CHANGE)
    d.close()
  })

  test('rejected, a cell keeps what it goes over, and a section its headers', async () => {
    const wide = (inside: string, more: string) => cell(inside, `${more}${change('tcPr', '<w:shd w:val="clear" w:fill="00FF00"/>')}`)
    const { xml, blocks } = await decided(false, tbl(wide(para('a'), '<w:gridSpan w:val="2"/>'), cell(para('b')) + wide(para('c'), '<w:vMerge w:val="restart"/>'), cell(para('d')) + wide('<w:p/>', '<w:vMerge/>')) + para('z'))
    expect((blocks[0] as Table).rows.map((r) => r.cells.map((c) => [c.colSpan, c.rowSpan, c.shd]))).toEqual([[[2, 1, '#00ff00']], [[1, 1, undefined], [1, 2, '#00ff00']], [[1, 1, undefined]]] as any)
    expect(xml).toMatch(/<w:gridSpan w:val="2"\/><w:shd /)
    const more = beside({ header1: ['hdr', para('Head')] })
    const d = await load(await bareDocx(para('a'), { ...more, sectPr: `<w:headerReference w:type="default" r:id="r-header1"/><w:pgSz w:w="15840" w:h="12240"/><w:sectPrChange ${by()}><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:sectPrChange>` }))
    await d.ed.reviewAll(false)
    expect(await d.xml()).toContain('<w:sectPr><w:headerReference w:type="default" r:id="r-header1"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>')
    d.close()
  })

  test('in what is not edited: a grid, the properties a row has of its table, a mark with a format and a change', async () => {
    const inner =
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:tblGridChange w:id="${++id}"><w:tblGrid><w:gridCol w:w="700"/></w:tblGrid></w:tblGridChange></w:tblGrid>` +
      `<w:tr><w:tblPrEx><w:jc w:val="center"/>${change('tblPrEx', '<w:jc w:val="right"/>')}</w:tblPrEx>${cell(p(run('in'), mark('ins')) + p(run('end'), `<w:rPr><w:b/>${change('rPr', '<w:i/>')}</w:rPr>`))}</w:tr></w:tbl>`
    const body = tbl(cell(inner + para('c')) + cell(para('d'))) + para('z')
    const yes = await decided(true, body)
    expect(yes.xml).toMatch(/<w:gridCol w:w="900"\/>[^]*<w:jc w:val="center"\/>[^]*>in<[^]*<w:pPr><w:rPr><w:b\/><\/w:rPr><\/w:pPr>[^]*>end</)
    const no = await decided(false, body)
    expect(no.xml).toMatch(/<w:gridCol w:w="700"\/>[^]*<w:jc w:val="right"\/>[^]*<w:i\/>[^]*>in<[^]*>end<\/w:t><\/w:r><\/w:p><\/w:tc>/)
    // (the change of the mark of a paragraph one edits is the editor's: rejecting the format leaves it)
    const d = await load(await bareDocx(p(run('one'), `<w:rPr><w:ins ${by()}/><w:b/>${change('rPr', '<w:i/>')}</w:rPr>`) + para('two')))
    await d.client.call('docx.settle', 'k', false)
    expect(await d.xml()).toMatch(/<w:rPr><w:ins [^>]*\/><w:i\/><\/w:rPr>/)
    d.close()
  })

  test('a drawing written a second time for older readers is counted once', async () => {
    const box = (x: string) => `<w:txbxContent>${x}</w:txbxContent>`
    const inside = p(ins('in'))
    const { done } = await decided(true, p(`<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:drawing><wp:inline><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:txbx>${box(inside)}</wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>${box(inside)}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`))
    expect(done).toBe(1)
  })

  test('a section: its page setup', async () => {
    const sect = `<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:sectPrChange ${by()}><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:sectPrChange>`
    const no = await decided(false, para('a'), { sectPr: sect })
    expect(no.ed.pageNow).toMatchObject({ w: 612, h: 792 })
    const yes = await decided(true, para('a'), { sectPr: sect })
    expect(yes.done).toBe(1)
  })
})

test('a field that is one thing to the editor: all of what it shows is a change, or a part of it', async () => {
  const field = (x: string) => `<w:fldSimple w:instr=" DATE ">${x}</w:fldSimple>`
  const d = await load(await bareDocx(`<w:p><w:r><w:t>On </w:t></w:r>${field(del('1 May'))}${field(ins('2 May'))}<w:r><w:t>, </w:t></w:r>${field(`<w:r><w:t>3 </w:t></w:r>${del('May')}${ins('June')}`)}</w:p>${para('z')}`))
  const file = await d.save()
  d.close()
  for (const [accept, text] of [[true, 'On 2 May, 3 June'], [false, 'On 1 May, 3 May']] as const) {
    const e = await load(file)
    expect(await e.ed.reviewAll(accept)).toEqual({ done: 4, left: 0 })
    const xml = await e.xml()
    expect(problems(xml)).toEqual([])
    expect([...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)/g)].map((m) => m[1]).join('')).toBe(`${text}z`)
    expect(xml.match(/fldSimple /g)).toHaveLength(2)
    e.ed.undo()
    await e.settle()
    expect((await e.xml()).match(/<w:(ins|del) /g)).toHaveLength(4)
    e.close()
  }
})

test('a ruby: changes in its guide text and in the text under it, also where its paragraph was split or copied here', async () => {
  const ruby = (rt: string, base: string) => `<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="18"/><w:hpsBaseText w:val="21"/><w:lid w:val="ja-JP"/></w:rubyPr><w:rt>${rt}</w:rt><w:rubyBase>${base}</w:rubyBase></w:ruby></w:r>`
  const both = ruby(run('ka') + ins('n') + del('m'), run('漢') + ins('字') + del('時'))
  const body = p(run('a') + both + run('b')) + tbl(cell(p(both)) + cell(para('x'))) + para('z')
  /** text and guide text of each ruby, in the order of the document */
  const rubies = (blocks: Block[]): string[] => blocks.flatMap((b) => (b.t === 'p' ? b.runs.flatMap((r) => (r.t === 'ref' && r.ruby ? [`${r.text}/${r.ruby.text}`] : [])) : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => rubies(c.blocks))) : []))
  for (const [accept, now] of [[true, '漢字/kan'], [false, '漢時/kam']] as const) {
    const { done, blocks } = await decided(accept, body)
    expect(done).toBe(8)
    expect(rubies(blocks)).toEqual([now, now])

    const d = await load(await bareDocx(body))
    opEnter(d.ed, caret('0', 1))
    await d.settle()
    const was = rubies(d.blocks)
    const clip = new Map<string, string>()
    const data = { files: [], setData: (k: string, v: string) => clip.set(k, v), getData: (k: string) => clip.get(k) ?? '' } as unknown as DataTransfer
    d.ed.copy({ a: { pa: '1', o: 0 }, f: { pa: '1', o: 2 } }, data, false)
    d.ed.pasteRich(caret('3', 0), data)
    await d.settle()
    expect(rubies(d.blocks)).toEqual([...was, was[0]])
    expect((await d.ed.reviewAll(accept)).left).toBe(0)
    expect(rubies(d.blocks)).toEqual([now, now, now])
    expect(await d.xml()).not.toMatch(MAY_CHANGE)
    const again = await d.reopen()
    expect(rubies(again.blocks)).toEqual([now, now, now])
    again.close()
    d.ed.undo()
    await d.settle()
    expect(rubies(d.blocks)).toEqual([...was, was[0]])
    d.close()
  }
})

test('text boxes, moved text, a paragraph made a list item', async () => {
  const box = (inside: string) => `<w:r><w:pict><v:shape style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${inside}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
  const body =
    p(run('box') + box(p(ins('in') + del('out')) + p(ins('whole'), mark('ins')) + para('last'))) +
    p(`<w:moveFromRangeStart w:id="901" w:author="Ann" w:name="m1"/><w:moveFrom ${by()}><w:r><w:t>moved</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="901"/>${run('stay')}`) +
    p(`<w:moveToRangeStart w:id="902" w:author="Ann" w:name="m1"/><w:moveTo ${by()}><w:r><w:t>moved</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="902"/>`) +
    p(run('item'), `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:ins ${by()}/></w:numPr>`)
  const list = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
  const yes = await decided(true, body, list)
  expect(yes.xml).toContain('>in<')
  expect(yes.xml).toContain('>whole<')
  expect(yes.xml).not.toContain('>out<')
  expect(yes.xml.match(/>moved</g)).toHaveLength(1)
  expect(yes.xml).toContain('<w:numId w:val="1"/>')
  const no = await decided(false, body, list)
  expect(no.xml).toContain('>out<')
  expect(no.xml).not.toContain('>whole<')
  expect(no.xml).not.toContain('numPr')
  expect(no.blocks[3].t === 'p' && no.blocks[3].marker).toBeFalsy()
})

test('a document with nothing tracked is left as it is', async () => {
  const d = await load(await bareDocx(para('a') + table([['b']]) + para('z')))
  expect(await d.ed.reviewAll(true)).toEqual({ done: 0, left: 0 })
  expect(d.ed.canUndo).toBe(false)
  expect(await d.client.call('dirty')).toBe(false)
  d.close()
})

test('typing after it goes on, and undo takes the steps back one by one', async () => {
  const d = await load(await bareDocx(p(run('look', `<w:b/><w:rPrChange ${by()}><w:rPr/></w:rPrChange>`) + ins('new')) + para('z')))
  await d.ed.reviewAll(false)
  d.ed.replace(['1'], [d.ed.withRuns(d.blocks[1] as any, [{ t: 'text', text: 'zebra', s: {} } as any])], caret('1', 5))
  d.ed.undo()
  d.ed.undo()
  await d.settle()
  expect(d.blocks.map(textOf)).toEqual(['looknew', 'z'])
  expect(await d.xml()).toMatch(/rPrChange[^]*<w:ins /)
  d.ed.redo()
  d.ed.redo()
  await d.settle()
  expect(d.blocks.map(textOf)).toEqual(['look', 'zebra'])
  expect(await d.xml()).not.toMatch(MAY_CHANGE)
  d.close()
})
void tableAt

describe('typed before the decision is made, or taken back', () => {
  const more = beside({ header1: ['hdr', p(ins('new') + del('old'))] })
  const open = async () => {
    const d = await load(await bareDocx(p(run('one') + ins('new')) + para('two'), { ...more, sectPr: '<w:headerReference w:type="default" r:id="r-header1"/><w:pgSz w:w="12240" w:h="15840"/>' }))
    const get = async (path: string) => (await parts(await d.save()))(path)
    /** whether the body, and the header, hold changes */
    const held = async () => (await d.settle(), [await get('word/document.xml'), await get('word/header1.xml')].map((x) => MAY_CHANGE.test(x)))
    return { d, held, type: () => opInsert(d.ed, caret('1', 3), 'X'), text: () => d.blocks.map(textOf) }
  }

  test('while it is made: undo takes back what was typed, or the decision', async () => {
    const { d, held, type, text } = await open()
    const done = d.ed.reviewAll(true)
    type()
    expect(await d.ed.reviewAll(true)).toEqual({ done: 0, left: 0 })
    await done
    expect(await held()).toEqual([false, false])
    d.ed.undo()
    expect(await held()).toEqual([true, true])
    expect(text()).toEqual(['onenew', 'twoX'])
    d.ed.undo()
    await d.settle()
    expect(text()).toEqual(['onenew', 'two'])
    expect(d.ed.canUndo).toBe(false)
    d.close()
  })

  test('while it is taken back: it stays, all of it, until undo comes to it', async () => {
    const { d, held, type, text } = await open()
    await d.ed.reviewAll(true)
    d.ed.undo()
    type()
    expect(await held()).toEqual([false, false])
    d.ed.undo()
    expect(await held()).toEqual([false, false])
    expect(text()).toEqual(['onenew', 'two'])
    d.ed.undo()
    expect(await held()).toEqual([true, true])
    d.close()
  })

  test('while it is done again: nothing of it is', async () => {
    const { d, held, type } = await open()
    await d.ed.reviewAll(true)
    d.ed.undo()
    await d.settle()
    d.ed.redo()
    type()
    expect(await held()).toEqual([true, true])
    expect(d.ed.canRedo).toBe(false)
    d.ed.undo()
    expect(await held()).toEqual([true, true])
    expect(d.ed.canUndo).toBe(false)
    d.close()
  })

  test('undo pressed twice at once takes back two steps', async () => {
    const { d, held, type, text } = await open()
    type()
    await d.ed.reviewAll(true)
    d.ed.undo()
    d.ed.undo()
    expect(await held()).toEqual([true, true])
    expect(text()).toEqual(['onenew', 'two'])
    d.close()
  })

  test('the document has something to save once a change was decided that is not in the text', async () => {
    const { d } = await open()
    let told = 0
    d.ed.onDirty = () => void told++
    d.ed.settle((await d.client.call('docx.settle', 'k', true))!)
    expect(told).toBeGreaterThan(0)
    d.close()
    // (nor in a header or the page: a comment)
    const e = await load(await bareDocx(para('x'), beside({ comments: ['comments', `<w:comment w:id="1" w:author="Ann">${p(ins('this'))}</w:comment>`] })))
    told = 0
    e.ed.onDirty = () => void told++
    e.ed.settle((await e.client.call('docx.settle', 'k', true))!)
    expect(told).toBeGreaterThan(0)
    e.close()
  })

  test('taken back, what was written in the meantime stays', async () => {
    const { d } = await open()
    const header = async () => plain(await (await parts(await d.save()))('word/header1.xml'))
    await d.client.call('docx.settle', 'k', true)
    expect(await header()).toEqual(['new'])
    await d.client.call('docx.hf', { parts: { header: [{ text: 'Mine' }] } })
    await d.client.call('docx.settle', 'k', null)
    expect(await header()).toEqual(['Mine'])
    d.close()
  })
})

describe('a row at the caret', () => {
  const grid = (d: Awaited<ReturnType<typeof load>>) => tableAt(d.blocks)?.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('|')).join())
  const row = (k: string, inside: string, who = 'Ann') => `<w:tr><w:trPr><w:${k} ${by(who)}/></w:trPr>${cell(p(inside))}</w:tr>`
  const body = () => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(para('head'))}</w:tr>${row('ins', ins('new'))}${row('del', del('old') + del('!', 'Bob'))}</w:tbl>${para('z')}`

  test('is accepted or rejected with what is in it, and not what somebody else did there', async () => {
    const d = await load(await bareDocx(body()))
    expect(d.ed.changeCount()).toBe(5)
    d.ed.input.sel = () => caret('0.2.0.0', 1)
    expect(d.ed.state(caret('0.2.0.0', 1))!.inChange).toBe(true)
    expect(d.ed.review(false)).toBe(1)
    await d.settle()
    expect(grid(d)).toEqual(['head', 'new', 'old!'])
    expect(await d.xml()).toMatch(/<w:t[^>]*>old<\/w:t>[^]*<w:del [^]*Bob/)
    d.ed.undo()
    d.ed.review(true)
    expect(grid(d)).toEqual(['head', 'new'])
    d.ed.input.sel = () => caret('0.1.0.0', 1)
    d.ed.review(false)
    expect(grid(d)).toEqual(['head'])
    expect(d.ed.changeCount()).toBe(0)
    d.close()
  })

  test('is a step through the changes, once', async () => {
    const d = await load(await bareDocx(body().replace(/<w:ins [^>]*><w:r>|<\/w:r><\/w:ins>/g, (x) => (x.startsWith('</') ? '</w:r>' : '<w:r>'))))
    const steps: string[] = []
    d.ed.input.sel = () => d.ed.input.lastSel
    d.ed.input.lastSel = caret('0.0.0.0')
    while (d.ed.gotoChange(1) && steps.length < 9) steps.push(`${d.ed.input.lastSel!.a.pa}:${d.ed.input.lastSel!.a.o}-${d.ed.input.lastSel!.f.o}`)
    expect(steps).toEqual(['0.1.0.0:0-0', '0.2.0.0:0-3', '0.2.0.0:3-4'])
    d.close()
  })
})

test('a table changed since, its change undone and the decision too: the change in the table of its cell is back', async () => {
  const nested = tbl(cell(p(run('in') + ins('new'))))
  const d = await load(await bareDocx(para('a') + tbl(cell(nested + para('one')) + cell(para('two'))) + para('z')))
  const changes = async () => (await d.xml()).match(/<w:ins [^]*?<\/w:ins>/g) ?? []
  const was = await changes()
  expect(was).toHaveLength(1)
  await d.ed.reviewAll(true)
  d.ed.input.lastSel = caret('1.0.1.0')
  d.ed.tableOp('rowBelow')
  await d.settle()
  expect(await changes()).toEqual([])
  d.ed.undo()
  await d.settle()
  d.ed.undo()
  await d.settle()
  expect(await changes()).toEqual(was)
  d.close()
})

for (const accept of [true, false])
  for (const when of ['before', 'after'] as const)
    test(`a change of format ${accept ? 'accepted' : 'rejected'} in a paragraph edited ${when} it, taken back: only its own text looks so`, async () => {
      const look = p(`<w:r><w:rPr><w:b/><w:rPrChange ${by()}><w:rPr/></w:rPrChange></w:rPr><w:t>Look</w:t></w:r>` + run(' tail'))
      const d = await load(await bareDocx(para('a') + look + para('z')))
      const bold = () => (d.blocks[1] as Paragraph).runs.map((r) => (r.t === 'text' ? [r.text, !!r.s.b] : [])) as unknown[]
      const type = async () => (opInsert(d.ed, caret('1', 9), 'X'), await d.settle())
      if (when === 'before') await type()
      const was = await d.xml()
      await d.ed.reviewAll(accept)
      await d.settle()
      if (when === 'after') await type()
      expect(await d.xml()).not.toMatch(MAY_CHANGE)
      d.ed.undo()
      await d.settle()
      if (when === 'after') (d.ed.undo(), await d.settle())
      expect(bold()).toEqual([['Look', true], [when === 'before' ? ' tailX' : ' tail', false]])
      expect(await d.xml()).toBe(was)
      d.close()
    })

test('a letter typed where bold text was deleted before its format was rejected is not shown bold', async () => {
  const d = await load(await bareDocx(p(`<w:r><w:rPr><w:b/><w:rPrChange ${by()}><w:rPr/></w:rPrChange></w:rPr><w:t>Look</w:t></w:r>` + run(' tail'))))
  opDelete(d.ed, { a: { pa: '0', o: 2 }, f: { pa: '0', o: 4 } })
  await d.settle()
  await d.ed.reviewAll(false)
  await d.settle()
  opInsert(d.ed, caret('0', 2), 'x')
  expect((d.blocks[0] as Paragraph).runs.map((r) => r.t === 'text' && !!r.s.b)).not.toContain(true)
  d.close()
})

describe('a check box and a list of a form', () => {
  const begin = (data: string) => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="F1"/><w:enabled/>${data}</w:ffData></w:fldChar></w:r>`
  const box = (instr = 'instrText') => begin('<w:checkBox><w:sizeAuto/><w:default w:val="1"/></w:checkBox>') + `<w:r><w:${instr} xml:space="preserve"> FORMCHECKBOX </w:${instr}></w:r>` + fld('end')
  const pick = begin('<w:ddList><w:listEntry w:val="Red"/></w:ddList>') + '<w:r><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r>' + fld('end')
  const each = (x: string) => x.split(/(?<=<\/w:r>)/).map((r) => `<w:ins ${by()}>${r}</w:ins>`).join('')
  const fields = (xml: string) => [...xml.matchAll(/fldCharType="(\w)/g)].map((m) => m[1]).join('')
  /** each: what is in the paragraph, and the fields left of it, accepted and rejected */
  const cases: Record<string, [string, string, string]> = {
    'put in': [`<w:ins ${by()}>${box()}</w:ins>`, 'be', ''],
    'put in run by run': [each(box()), 'be', ''],
    deleted: [`<w:del ${by()}>${box('delInstrText')}</w:del>`, '', 'be'],
    'put in and deleted': [`<w:ins ${by()}><w:del ${by('Ben')}>${box('delInstrText')}</w:del></w:ins>`, '', ''],
    'a list, its format changed': [pick.replace(/<w:r>/g, `<w:r><w:rPr><w:b/><w:rPrChange ${by()}><w:rPr/></w:rPrChange></w:rPr>`), 'be', 'be'],
  }
  for (const [name, [inside, yes, no]] of Object.entries(cases))
    for (const accept of [true, false])
      test(`${name}: ${accept ? 'accepted' : 'rejected'}`, async () => {
        for (const body of [p(run('q ') + inside + run(' r')), para('a') + tbl(cell(p(inside)) + cell(para('x'))) + para('z')]) {
          const { xml } = await decided(accept, body)
          expect(fields(xml)).toBe(accept ? yes : no)
        }
      })
})

for (const accept of [true, false])
  test(`changes in a Word document embedded in the file are ${accept ? 'accepted' : 'rejected'} as its own`, async () => {
    const inner = await bareDocx(
      p(run('one ') + ins('in') + del('out')) + p(`<w:r><w:rPr><w:b/><w:rPrChange ${by()}><w:rPr/></w:rPrChange></w:rPr><w:t>bold</w:t></w:r>`) +
        tbl(cell(para('a')) + cell(para('b')), `<w:trPr><w:ins ${by()}/></w:trPr>${cell(p(ins('c')))}${cell(p(ins('d')))}`) + p(`<w:moveTo ${by()}>${run('moved')}</w:moveTo>`),
    )
    const d = await load(await bareDocx(para('before') + '<w:altChunk r:id="r-in"/>' + p(ins('after')), {
      files: { 'word/in.docx': new Uint8Array(await inner.arrayBuffer()) },
      rels: `<Relationship Id="r-in" Type="${REL}/aFChunk" Target="in.docx"/>`,
      types: '<Override PartName="/word/in.docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
    }))
    expect((await d.ed.reviewAll(accept)).left).toBe(0)
    const xml = await (await parts(await d.save()))('word/document.xml')
    expect(xml).not.toMatch(MAY_CHANGE)
    expect(problems(xml)).toEqual([])
    d.close()
    expect(plain(xml).join('|')).toBe(accept ? 'before|one in|bold|a|b|c|d|moved|after' : 'before|one out|bold|a|b||')
    expect(xml.includes('<w:b/>')).toBe(accept)
  })
