/** Rows of exact height, turned text, hidden rows, lines across a cell and cells that stand apart (#325) */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { DocxDocument } from '../src/core/docx/parser'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { isHidden, shownRows, tableFrame, withoutHidden } from '../src/core/docx/table-look'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { docxToText } from '../src/react/file/text'
import { bareDocx, mode, para } from './docx-builder'
import { caret, load, tableAt } from './docx-table-harness'
import { testFont } from './font-builder'

// (every character 16 px wide, every line 16 px high)
const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em"/><w:sz w:val="24"/>'
const MAR = '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>'
const line = (s: string, sz = 8) => `<w:${s} w:val="single" w:sz="${sz}" w:color="FF0000"/>`
const LINES = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => line(s)).join('')}</w:tblBorders>`
const cell = (text: string, pr = '') => `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/>${pr}</w:tcPr>${text.split('|').map((t) => para(t)).join('')}</w:tc>`
const row = (cells: string[], pr = '') => `<w:tr>${pr && `<w:trPr>${pr}</w:trPr>`}${cells.join('')}</w:tr>`
const tbl = (rows: string[], pr = '', cols = 2) => `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/>${pr}${MAR}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(cols)}</w:tblGrid>${rows.join('')}</w:tbl>`
const turn = (d: string) => `<w:textDirection w:val="${d}"/>`
const exact = (px: number) => `<w:trHeight w:val="${px * 15}" w:hRule="exact"/>`
const HIDDEN = '<w:hidden/>'

const open = async (body: string, styles = '') => {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(body, { rPrDefault: RPR, styles, settings: mode(15) }))))
  return DocxDocument.open(pkg, (await pkg.mainPart()).path)
}
const first = async (body: string, styles = '') => tableAt((await readDocx(await open(body, styles))).blocks)

type Placed = { s: string; x: number; y: number }
interface Drawn { texts: Placed[]; lines: { from: [number, number]; to: [number, number] }[] }
const times = (m: Matrix, x: number, y: number): [number, number] => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]
/** the text and the straight lines of each page, px from the top left corner of its text */
async function draw(body: string): Promise<Drawn[]> {
  const pages = await docxPages(await readDocx(await open(body)), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  return pages.map((p) => {
    const out: Drawn = { texts: [], lines: [] }
    const at = (x: number, y: number): [number, number] => [Math.round((x - 96) * 100) / 100, Math.round((y - 96) * 100) / 100]
    const walk = (items: DrawItem[], m: Matrix) => {
      for (const i of items) {
        if (i.t === 'group') {
          const g = i.transform ?? [1, 0, 0, 1, 0, 0]
          walk(i.items, [m[0] * g[0] + m[2] * g[1], m[1] * g[0] + m[3] * g[1], m[0] * g[2] + m[2] * g[3], m[1] * g[2] + m[3] * g[3], ...times(m, g[4], g[5])])
        } else if (i.t === 'text') {
          const [x, y] = at(...times(m, i.x, i.y))
          out.texts.push({ s: i.text, x, y })
        } else if (i.t === 'path' && i.stroke && i.d.length === 2) {
          const [a, b] = i.d as unknown as { x: number; y: number }[]
          out.lines.push({ from: at(...times(m, a.x, a.y)), to: at(...times(m, b.x, b.y)) })
        }
      }
    }
    walk(p.items, [1, 0, 0, 1, 0, 0])
    return out
  })
}

describe('what a table says of its rows and cells is read (#325)', () => {
  test('hidden rows, turned text by both names, lines across', async () => {
    const t = await first(tbl([row([cell('a', turn('btLr')), cell('b', turn('tbRlV'))]), row([cell('c', turn('lrTb')), cell('d', `<w:tcBorders>${line('tl2br')}${line('tr2bl', 4)}</w:tcBorders>`)], HIDDEN), row([cell('e', turn('odd')), cell('f')], '<w:hidden w:val="0"/>')]))
    expect(t.rows.map((r) => r.cells.map((c) => c.turn))).toEqual([['lr', 'rl'], [undefined, undefined], [undefined, undefined]])
    expect(t.rows.map((r) => r.hidden)).toEqual([undefined, true, undefined])
    expect(t.rows[1].cells[1].cross).toEqual({ down: '1pt solid #ff0000', up: '0.5pt solid #ff0000' })
    expect(t.rows[0].cells[0].cross).toBeUndefined()
  })

  test('the room between cells: of the table or its style; no line is shared, the outer ones are the table\'s', async () => {
    const apart = (w: string) => `<w:tblCellSpacing ${w}/>`
    const t = await first(tbl([row([cell('a'), cell('b')])], apart('w:w="15" w:type="dxa"') + LINES))
    expect(t.look?.gap).toBe(1.5)
    expect(tableFrame(t)).toEqual({ t: '1pt solid #ff0000', r: '1pt solid #ff0000', b: '1pt solid #ff0000', l: '1pt solid #ff0000' })
    expect(t.rows[0].cells.map((c) => c.borders)).toEqual(Array(2).fill({ t: '1pt solid #ff0000', r: '1pt solid #ff0000', b: '1pt solid #ff0000', l: '1pt solid #ff0000' }))
    const style = `<w:style w:type="table" w:styleId="S"><w:name w:val="S"/><w:tblPr>${apart('w:w="40" w:type="dxa"')}</w:tblPr></w:style>`
    expect((await first(tbl([row([cell('a')])], '<w:tblStyle w:val="S"/>'), style)).look?.gap).toBe(4)
    expect((await first(tbl([row([cell('a')])], `<w:tblStyle w:val="S"/>${apart('w:w="0" w:type="dxa"')}`), style)).look?.gap).toBeUndefined()
    for (const odd of ['w:w="-20" w:type="dxa"', 'w:w="50" w:type="pct"', 'w:type="nil"', 'w:w="x"']) expect((await first(tbl([row([cell('a')])], apart(odd)))).look?.gap).toBeUndefined()
    expect((await first(tbl([row([cell('a')])], apart('w:w="99999999" w:type="dxa"')))).look?.gap).toBe(3168)
  })

  test('a merged cell goes over the shown rows; the row it begins in stays', async () => {
    const [start, on] = ['<w:vMerge w:val="restart"/>', '<w:vMerge/>']
    const t = await first(tbl([row([cell('m', start), cell('1')]), row([cell('', on), cell('2')], HIDDEN), row([cell('', on), cell('3')])]))
    expect([shownRows(t, 0, 3), withoutHidden(t).rows.length, withoutHidden(t).rows[0].cells[0].rowSpan]).toEqual([2, 2, 2])
    expect(withoutHidden(t)).toBe(withoutHidden(t))
    const u = await first(tbl([row([cell('m', start), cell('1')], HIDDEN), row([cell('', on), cell('2')])]))
    expect(u.rows.map(isHidden)).toEqual([false, false])
    const plain = await first(tbl([row([cell('a'), cell('b')])]))
    expect(withoutHidden(plain)).toBe(plain)
  })
})

describe('in the PDF (#325)', () => {
  const at = (d: Drawn, s: string) => d.texts.find((t) => t.s === s)

  test('hidden rows take no place and are not written', async () => {
    const [p] = await draw(tbl([row([cell('A'), cell('B')]), row([cell('C'), cell('D')], HIDDEN), row([cell('E'), cell('F')])]) + para('Z'))
    expect(p.texts.map((t) => t.s)).toEqual(['A', 'B', 'E', 'F', 'Z'])
    expect(at(p, 'E')!.y - at(p, 'A')!.y).toBe(16)
    expect(at(p, 'Z')!.y - at(p, 'A')!.y).toBeCloseTo(32, 3)
  })

  test('text turned up and down is as long as it needs, the row as high', async () => {
    const [p] = await draw(tbl([row([cell('ABCDEFGH', turn('btLr')), cell('IJKL', turn('tbRl'))])]) + para('Z'))
    // (8 characters of 16 px: from the bottom of the row up, its first line at the left)
    const [up, down, z] = [at(p, 'ABCDEFGH')!, at(p, 'IJKL')!, at(p, 'Z')!]
    expect(Math.abs(up.y - 128)).toBeLessThan(0.5)
    expect(up.x).toBeGreaterThan(8)
    expect(up.x).toBeLessThan(16)
    // (from the top down, its first line at the right)
    expect(down.y).toBe(0)
    expect(down.x).toBeGreaterThan(184)
    expect(down.x).toBeLessThan(192)
    expect(Math.abs(z.y - at((await draw(para('Z')))[0], 'Z')!.y - 128)).toBeLessThan(0.5)
  })

  test('in a row of exact height it breaks there, and does not grow the row', async () => {
    const [p] = await draw(tbl([row([cell('AB CD EF', turn('btLr')), cell('x')], exact(40))]) + para('Z'))
    expect(p.texts.filter((t) => /[A-F]/.test(t.s)).map((t) => [t.s.trim(), t.y])).toEqual([['AB', 40], ['CD', 40], ['EF', 40]])
    expect(at(p, 'Z')!.y - at((await draw(para('Z')))[0], 'Z')!.y).toBeCloseTo(40, 3)
  })

  test('the vertical alignment goes across the lines', async () => {
    const x = async (v: string) => at((await draw(tbl([row([cell('AB', turn('btLr') + `<w:vAlign w:val="${v}"/>`), cell('x')])])))[0], 'AB')!.x
    const [top, mid, bottom] = [await x('top'), await x('center'), await x('bottom')]
    expect(mid - top).toBeCloseTo(42, 3)
    expect(bottom - top).toBeCloseTo(84, 3)
  })

  test('a long text is not longer than a page has room for, and the table goes on', async () => {
    const d = await draw(tbl([row([cell('a'), cell('b')]), row([cell(Array(80).fill('ABCD').join(' '), turn('tbRl')), cell('x')]), row([cell('L'), cell('M')])]))
    expect(d.flatMap((p) => p.texts).filter((t) => t.s === 'L').length).toBe(1)
    expect(d.length).toBeLessThan(3)
    for (const p of d) for (const t of p.texts) expect(t.y).toBeLessThanOrEqual(864)
  })

  test('lines across a cell go from corner to corner', async () => {
    const [p] = await draw(tbl([row([cell('A', `<w:tcBorders>${line('tl2br')}${line('tr2bl')}</w:tcBorders>`), cell('B')], exact(50))]))
    expect(p.lines).toEqual([{ from: [0, 0], to: [100, 50] }, { from: [0, 50], to: [100, 0] }])
  })

  test('cells that stand apart have the room around them, and the table its frame', async () => {
    const [p] = await draw(tbl([row([cell('A'), cell('B')]), row([cell('C'), cell('D')])], `<w:tblCellSpacing w:w="75" w:type="dxa"/>${LINES}`) + para('Z'))
    // (10 px between two cells and at the edges; columns of 100 px)
    expect(at(p, 'A')!.x).toBe(10)
    expect(at(p, 'B')!.x).toBe(105)
    expect(at(p, 'C')!.y - at(p, 'A')!.y).toBeCloseTo(26, 3)
    expect(at(p, 'Z')!.y - at((await draw(para('Z')))[0], 'Z')!.y).toBeCloseTo(62, 3)
    const has = (a: number[], b: number[]) => p.lines.some((l) => JSON.stringify([l.from, l.to]) === JSON.stringify([a, b]))
    expect(has([0, 0], [200, 0])).toBe(true)
    expect(has([0, 62], [200, 62])).toBe(true)
    expect(has([10, 10], [95, 10])).toBe(true)
    expect(has([105, 36], [190, 36])).toBe(true)
  })

  test('a right-to-left table has them the other way round: its first column with the room of the edge at the right', async () => {
    const lines = `<w:tblBorders>${line('left', 16)}${line('right', 8)}</w:tblBorders>`
    const body = tbl([row([cell('A'), cell('B')]), row([cell('H'), cell('I')], HIDDEN), row([cell('C', turn('btLr')), cell('D')])], `<w:bidiVisual/><w:tblCellSpacing w:w="75" w:type="dxa"/>${lines}`)
    const t = await first(body)
    expect(tableFrame(t)).toEqual({ t: undefined, r: '2pt solid #ff0000', b: undefined, l: '1pt solid #ff0000' })
    expect(withoutHidden(t).bidi).toBe(true)
    const [p] = await draw(body + para('Z'))
    // (the table is at the right of the text)
    const end = Math.max(...p.lines.flatMap((l) => [l.from[0], l.to[0]]))
    expect([at(p, 'A')!.x - end, at(p, 'B')!.x - end]).toEqual([-95, -190])
    expect(at(p, 'C')!.x).toBeGreaterThan(end - 95)
    expect(p.texts.map((x) => x.s).sort()).toEqual(['A', 'B', 'C', 'D', 'Z'])
  })
})

describe('in the editor and in what is saved (#325)', () => {
  const BODY = tbl([row([cell('a', turn('btLr')), cell('b', `<w:tcBorders>${line('tl2br')}</w:tcBorders>`)]), row([cell('h'), cell('i')], HIDDEN), row([cell('c'), cell('d')])], '<w:tblCellSpacing w:w="15" w:type="dxa"/>') + para('z')

  test('Tab goes past a hidden row, both ways', async () => {
    const d = await load(await bareDocx(BODY))
    const go = (pa: string, back: boolean) => (d.ed.tab(caret(pa), back), (d.ed as unknown as { pendingSel?: { f: { pa: string } } }).pendingSel?.f.pa)
    expect(go('0.0.1.0', false)).toBe('0.2.0.0')
    expect(go('0.2.0.0', true)).toBe('0.0.1.0')
    d.close()
  })

  test('a row put in leaves them as they are, in the file too; it is not hidden', async () => {
    const d = await load(await bareDocx(BODY))
    d.ed.input.lastSel = caret('0.0.0.0')
    d.ed.tableOp('rowBelow')
    const next = await d.reopen()
    for (const t of [tableAt(d.blocks), tableAt(next.blocks)]) {
      expect(t.rows.map((r) => !!r.hidden)).toEqual([false, false, true, false])
      expect([t.rows[0].cells[0].turn, t.rows[1].cells[0].turn, t.rows[0].cells[1].cross?.down, t.look?.gap]).toEqual(['lr', 'lr', '1pt solid #ff0000', 1.5])
    }
    expect(tableAt(d.blocks).rows[1].cells[1].cross).toEqual(tableAt(next.blocks).rows[1].cells[1].cross)
    next.close()
    d.close()
  })

  test('the text of the document does not have it', async () => {
    const { blocks } = await readDocx(await open(BODY))
    expect(docxToText(blocks)).not.toContain('h')
    expect(docxToText(blocks)).toContain('c\td')
  })
})
