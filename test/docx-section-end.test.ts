/**
 * The empty paragraph that ends a section: Word gives it no number and does not count it, and begins no page for its
 * "Page break before".
 */
import { expect, test } from 'bun:test'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import type { Block } from '../src/core/docx/types'
import { bareDocx, listParts, para } from './docx-builder'
import { docxRoom } from './docx-room'
import { caret, load } from './docx-table-harness'

const NUM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
const DECIMAL = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
const SECT = '<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="6000" w:h="6000"/></w:sectPr>'
const item = (runs: string, more = '') => `<w:p><w:pPr>${NUM}${more}</w:pPr>${runs}</w:p>`
const t = (s: string) => `<w:r><w:t>${s}</w:t></w:r>`
const BODY = item(t('a')) + item('', SECT) + item(t('b'))
/** "^": a page begins there */
const shown = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? `${b.pb ? '^' : ''}${b.marker?.text ?? ''}${b.runs.map((r) => (r.t === 'text' ? r.text : '|')).join('')}` : b.t))

test('it has no number and is not counted, until something is written in it', async () => {
  const { a, b, shows } = await docxRoom(BODY, shown, DECIMAL)
  const was = ['1.a', '', 'sect', '2.b']
  expect(await shows()).toEqual(was)
  opInsert(a.ed, caret('1', 0), 'x')
  expect(await shows()).toEqual(['1.a', '2.x', 'sect', '3.b'])
  opBackspace(b.ed, caret('1', 1))
  expect(await shows()).toEqual(was)
  opEnter(a.ed, caret('1', 0))
  expect(await shows()).toEqual(['1.a', '2.', '', 'sect', '3.b'])
  a.ed.undo()
  expect(await shows()).toEqual(was)
  a.ed.undo()
  // (undone after the other one took the letter away again: nothing is left of it)
  expect(await shows()).toEqual(was)
})

test('one that holds a text box is counted before the items in the box, as when it is counted again', async () => {
  const box = `<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>${item(t('in'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`
  const d = await load(await bareDocx(item(t('a')) + item(box, SECT) + item(t('b')), DECIMAL))
  const markers = () => {
    const [, p] = d.blocks
    const inside = p.t === 'p' && p.runs.flatMap((r) => (r.t === 'box' ? r.blocks : []))
    return [...shown(d.blocks).map((s) => s.replace('|', '')), ...shown(inside || [])]
  }
  const was = ['1.a', '2.', 'sect', '4.b', '3.in']
  expect(markers()).toEqual(was)
  opEnter(d.ed, caret('0', 0))
  await d.settle()
  d.ed.undo()
  await d.settle()
  expect(markers()).toEqual(was)
  d.close()
})

test('a page break put in there, or at the end of the text before the section break, is a break of its own', async () => {
  for (const text of ['', 'x'])
    for (const tracking of [false, true]) {
      const d = await load(await bareDocx(para('a') + `<w:p><w:pPr>${SECT}</w:pPr>${text && t(text)}</w:p>` + para('b')))
      const was = await d.xml()
      d.ed.tracking = tracking
      d.ed.input.sel = () => caret('1', text.length)
      d.ed.insertPageBreak()
      await d.settle()
      const now = ['a', text, '^', '', 'sect', 'b']
      expect(shown(d.blocks)).toEqual(now)
      const xml = await d.xml()
      expect(xml.match(/<w:br w:type="page"\/>/g)).toHaveLength(1)
      expect(xml).not.toContain('pageBreakBefore')
      const again = await d.reopen()
      expect(shown(again.blocks)).toEqual(now)
      again.close()
      d.ed.undo()
      await d.settle()
      expect(await d.xml()).toBe(was)
      d.close()
    }
})
