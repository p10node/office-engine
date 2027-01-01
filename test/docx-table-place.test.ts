import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import { bareDocx, para } from './docx-builder'
import { caret, load } from './docx-table-harness'

/** 800 × 400 px pictures, as a browser would measure them */
const real = (globalThis as { Image?: unknown }).Image
beforeAll(() => {
  ;(globalThis as { Image?: unknown }).Image = class {
    naturalWidth = 800
    naturalHeight = 400
    onload?: () => void
    set src(_: string) {
      queueMicrotask(() => this.onload?.())
    }
  }
})
afterAll(() => void ((globalThis as { Image?: unknown }).Image = real))

const picture = () => new File([new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])], 'p.png', { type: 'image/png' })
const widths = (xml: string) => [...xml.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g)].map((m) => [Number(m[1]) / 12700, Number(m[2]) / 12700])
const tbl = (cols: number[], cells: string[], tblPr = '') =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${tblPr}</w:tblPr><w:tblGrid>${cols.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid><w:tr>${cells.join('')}</w:tr></w:tbl>`
const cell = (text: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${para(text)}</w:tc>`

describe('a picture put into a table cell fits it (#756)', () => {
  const insert = async (body: string, pa: string) => {
    const d = await load(await bareDocx(body + para('z')))
    await d.ed.insertImages([picture()], caret(pa))
    const got = widths(await d.xml())
    d.close()
    return got
  }
  const three = tbl([2000, 2000, 5360], [cell('Item'), cell('North'), cell('South')])

  test('the cell without its margins, the height in proportion', async () => {
    const [[w, h]] = await insert(three, '0.0.0.0')
    expect(w).toBeCloseTo(100 - 10.8, 0)
    expect(h).toBeCloseTo(w / 2, 0)
  })

  test('the columns a merged cell spans, margins of its own, and outside a table the text', async () => {
    const merged = tbl([2000, 2000, 5360], [cell('a', '<w:gridSpan w:val="2"/><w:tcMar><w:left w:w="400" w:type="dxa"/><w:right w:w="400" w:type="dxa"/></w:tcMar>'), cell('b')])
    expect((await insert(merged, '0.0.0.0'))[0][0]).toBeCloseTo(200 - 40, 0)
    expect((await insert(three, '1'))[0][0]).toBeCloseTo(468, 0)
  })

  test('pictures pasted in a cell, and in the cells of a pasted table', async () => {
    const d = await load(await bareDocx(three + para('z')))
    const src = `data:image/png;base64,${btoa('x')}`
    const paste = async (at: string, item: unknown) => (d.ed as unknown as { pasteItems(s: unknown, i: unknown[]): Promise<void> }).pasteItems(caret(at), [item])
    await paste('0.0.1.0', { runs: [{ t: 'img', target: src, w: 600, h: 300 }] })
    await paste('1', { runs: [], table: [[0, 1, 2, 3].map(() => ({ colSpan: 1, rowSpan: 1, paras: [{ runs: [{ t: 'img', target: src, w: 600, h: 300 }] }] }))] })
    const got = widths(await d.xml()).map(([w]) => Math.round(w))
    expect(got).toEqual([89, 106, 106, 106, 106])
    d.close()
  })

  test('a table as wide as the text, in a document of Word 2010: wider by its margins (#1620)', async () => {
    const shared = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid><w:gridCol w:w="100"/><w:gridCol w:w="100"/></w:tblGrid><w:tr>${cell('a')}${cell('b')}</w:tr></w:tbl>`
    const wide = async (old: boolean) => {
      const d = await load(await bareDocx(shared + para('z')))
      d.ed.oldTables = old
      await d.ed.insertImages([picture()], caret('0.0.0.0'))
      const [[w]] = widths(await d.xml())
      d.close()
      return w
    }
    expect(await wide(false)).toBeCloseTo(234 - 10.8, 0)
    expect(await wide(true)).toBeCloseTo(234 + 5.4 - 10.8, 0)
  })

  test('“fit” of a picture that is in a cell', async () => {
    const d = await load(await bareDocx(three + para('z')))
    await d.ed.insertImages([picture()], caret('0.0.0.0'))
    d.ed.input.lastSel = { a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.0.0.0', o: 1 } }
    d.ed.resizeImage(3)
    await d.settle()
    d.ed.input.lastSel = { a: { pa: '0.0.0.0', o: 0 }, f: { pa: '0.0.0.0', o: 1 } }
    d.ed.resizeImage('fit')
    expect(widths(await d.xml())[0][0]).toBeCloseTo(89.2, 0)
    d.close()
  })
})
