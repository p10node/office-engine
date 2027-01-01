/** A formula typed over the one of a table's calculated column: every row takes it (#1588) */
import { expect, test } from 'bun:test'
import { book, rows, unzip } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const OWN = 'T[[#This Row],[Qty]]*T[[#This Row],[Price]]'
const open = async () => {
  const file = await book({
    sheets: [{ name: 'S', rows: rows([['Qty', 'Price', 'Amount'], ...[[10, 2], [4, 5], [7, 3]].map(([q, p]) => [q, p, { f: OWN, v: q * p }])]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="A1:C4" totalsRowShown="0"><tableColumns count="3"><tableColumn id="1" name="Qty"/><tableColumn id="2" name="Price"/><tableColumn id="3" name="Amount"><calculatedColumnFormula>${OWN}</calculatedColumnFormula></tableColumn></tableColumns></table>`,
    },
  })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true, onSave: true })
}

test('typed in one cell, the formula is in all of them; one Undo leaves it in the cell, the next takes it back', async () => {
  const v = await open()
  const shown = async (...want: string[]) => {
    for (const [i, x] of want.entries()) await v.waitShown(`C${i + 2}`, x)
  }
  await shown('20', '20', '21')
  await v.typeCell('C3', '=[@Qty]*[@Price]*2')
  await shown('40', '40', '42')
  const zip = await unzip(new Blob([(await v.save()).bytes as Uint8Array<ArrayBuffer>]))
  expect([...(await zip.text('xl/worksheets/sheet1.xml')).matchAll(/<f>([^<]*)</g)].map((m) => m[1])).toEqual(Array(3).fill(`${OWN}*2`))
  expect(await zip.text('xl/tables/table1.xml')).toContain(`<calculatedColumnFormula>${OWN}*2</calculatedColumnFormula>`)
  await v.page.keyboard.press('ControlOrMeta+z')
  await shown('20', '40', '21')
  await v.page.keyboard.press('ControlOrMeta+z')
  await shown('20', '20', '21')
  expect(v.errors).toEqual([])
})

test('a value typed is an exception, and a formula typed beside it changes its cell only', async () => {
  const v = await open()
  await v.typeCell('C3', '5')
  await v.waitShown('C3', '5')
  await v.typeCell('C4', '=[@Qty]')
  await v.waitShown('C4', '7')
  await v.waitShown('C2', '20')
  await v.waitShown('C3', '5')
  expect(v.errors).toEqual([])
})
