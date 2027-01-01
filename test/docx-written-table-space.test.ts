/** A table written into a document says the space at the sides of its cells: Word leaves none where nothing says it (#1640) */
import { expect, test } from 'bun:test'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para } from './docx-builder'
import { caret, load } from './docx-table-harness'

const SPACE = '<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>'
const documentOf = async (docx: Blob) => (await ZipArchive.open(new BlobSource(docx))).text('word/document.xml')
/** the properties of each table of the file `name` saved as a Word document */
async function tables(name: string, text: string): Promise<string[]> {
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([text]), { name })
  await engine.call('docx.start', [])
  return (await documentOf((await engine.call('save', [])) as Blob)).match(/<w:tblPr>.*?<\/w:tblPr>/g) ?? []
}

const HTML = '<table border="1"><tr><td>Item</td><td>Plan</td></tr></table>'
test('a table of a Markdown file, of an HTML file, and of a mail, where its head is one too', async () => {
  const files: [string, string, number][] = [
    ['a.md', '# Costs\n\n| Item | Plan |\n|---|---:|\n| Survey | 1,200 |\n', 1],
    ['a.html', HTML, 1],
    ['a.eml', `From: a@b.example\r\nSubject: s\r\nMIME-Version: 1.0\r\nContent-Type: text/html\r\n\r\n${HTML}\r\n`, 2],
  ]
  for (const [name, text, n] of files) {
    const all = await tables(name, text)
    expect([name, all.length]).toEqual([name, n])
    // (where the schema has it: after the layout, before the look)
    for (const pr of all) expect(pr).toContain(`<w:tblLayout w:type="fixed"/>${SPACE}<w:tblLook `)
  }
})

test('a table put into a document: where its styles give a cell no space', async () => {
  const grid = (more: string) => `<w:style w:type="table" w:styleId="TableGrid"${more}</w:style>`
  const normal = '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
  const mar = (...sides: string[]) => `<w:tblPr><w:tblCellMar>${sides.map((s) => `<w:${s} w:w="200" w:type="dxa"/>`).join('')}</w:tblCellMar></w:tblPr>`
  const cases: [string, string, string][] = [
    ['no style of tables', '', SPACE],
    ['a grid on no other style', grid('><w:name w:val="Table Grid"/>'), SPACE],
    ['a grid on the usual table', normal + grid('><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/>'), ''],
    ['a usual table alone', normal, ''],
    ['a grid that says it for the whole table in a part of its own', grid(`><w:name w:val="Table Grid"/><w:tblStylePr w:type="wholeTable">${mar('left', 'right')}</w:tblStylePr>`), ''],
    ['a grid that says the top and the bottom', grid(`><w:name w:val="Table Grid"/>${mar('top', 'bottom')}`), SPACE],
    ['a grid that says the left', grid(`><w:name w:val="Table Grid"/>${mar('left')}`), SPACE.replace(/<w:left [^>]*>/, '')],
  ]
  for (const [name, styles, said] of cases) {
    const d = await load(await bareDocx(para('a') + '<w:p/>', { styles }))
    d.ed.input.lastSel = caret('1')
    d.ed.insertTable(1, 2)
    await d.settle()
    const pr = (await d.xml()).match(/<w:tblPr>.*?<\/w:tblPr>/)![0]
    expect([name, pr.match(/<w:tblCellMar>.*<\/w:tblCellMar>/)?.[0] ?? '']).toEqual([name, said])
    // (in a document of Word 2010 or earlier it is in line with the text only where an indent is said: see `tableShift`)
    expect([name, pr.includes('<w:tblInd w:w="0" w:type="dxa"/>')]).toEqual([name, !styles.includes('Normal Table')])
    expect(pr).toMatch(/<w:tblW [^>]*\/>(<w:tblInd [^>]*\/>)?(<w:tblBorders>.*<\/w:tblBorders>)?(<w:tblCellMar>.*<\/w:tblCellMar>)?<w:tblLook /)
    d.close()
  }
})
