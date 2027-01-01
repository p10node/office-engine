/** Tracked changes of .doc and .rtf files that Word writes in one place only: Accept all and Reject all give what Word does. */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { Cfb } from '../src/core/legacy/cfb'
import { docToDocx } from '../src/core/legacy/doc'
import { rtfToDocx } from '../src/core/legacy/rtf'
import { C, DocBuilder, type Cell } from './doc-builder'
import { load, textOf } from './docx-table-harness'
import { bytesOf } from './legacy-open'

const docs: { close(): void }[] = []
afterEach(() => {
  for (const d of docs.splice(0)) d.close()
})

const lines = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? textOf(b) : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('/')).join('|')).join(';') : b.t))

/** the file as opened, and what is left of it after Accept all and after Reject all, saved and opened again */
async function decided(file: () => Promise<Blob>) {
  const open = async (b: Blob) => {
    const d = await load(b)
    docs.push(d)
    return d
  }
  const out: string[][] = []
  for (const accept of [true, false]) {
    const d = await open(await file())
    await d.ed.reviewAll(accept)
    expect(await d.xml()).not.toMatch(/<w:(ins|del) /)
    out.push(lines((await open(await d.save())).blocks))
  }
  return { xml: await (await open(await file())).xml(), accepted: out[0], rejected: out[1] }
}

const doc = (make: (d: DocBuilder) => void) => async () => {
  const d = new DocBuilder()
  d.authors = ['Ann', 'Bob']
  make(d)
  return docToDocx(Cfb.open(d.build()))
}
const row = (...cells: string[]): Cell[] => cells.map((c) => ({ paras: [c] }))

describe('a table row put in or taken out', () => {
  const expected = { accepted: ['Desk|1;Chair|2', 'after'], rejected: ['Desk|1;Lamp|3', 'after'] }

  test('DOC: the mark at the end of the row', async () => {
    const { xml, ...left } = await decided(
      doc((d) => {
        d.table({ widths: [2000, 2000], rows: [row('Desk', '1'), row('Chair', '2'), row('Lamp', '3')], rowMarks: [[], C.rmIns(0), C.rmDel(1)] })
        d.p('after')
      }),
    )
    expect(xml.match(/<w:trPr><w:(ins|del) [^>]*author="[^"]*"/g)?.map((m) => m.replace(/ w:id="\d+"/, ''))).toEqual(['<w:trPr><w:ins w:author="Ann"', '<w:trPr><w:del w:author="Bob"'])
    expect(left).toEqual(expected)
  })

  test('DOC: a row of a table in a cell', async () => {
    const inner = { widths: [1000, 1000], rows: [row('a', 'b'), row('c', 'd')], rowMarks: [[], C.rmIns(0)] }
    const { xml } = await decided(doc((d) => d.table({ widths: [4000], rows: [[{ paras: ['out'], table: inner }]] })))
    expect(xml.match(/<w:tr>(?:<w:trPr>)?/g)).toEqual(['<w:tr>', '<w:tr>', '<w:tr><w:trPr>'])
    expect(xml).toContain('<w:tr><w:trPr><w:ins ')
  })

  test('DOC: with the marks of its cells too, and with those of some of them only', async () => {
    const table = (marks: (number[] | undefined)[]) =>
      doc((d) => {
        d.table({ widths: [2000, 2000], rows: [row('a', 'b'), row('c', 'd').map((c, i) => ({ ...c, mark: marks[i] }))], rowMarks: [[], C.rmIns(0)] })
        d.p('after')
      })
    expect((await decided(table([C.rmIns(0), C.rmIns(0)]))).rejected).toEqual(['a|b', 'after'])
    // (as in RTF: text that was never tracked is not taken away with the row)
    expect((await decided(table([undefined, C.rmIns(0)]))).rejected[0]).toStartWith('a|b;c|')
  })

  test('RTF: as Word writes it, the cells without a mark', async () => {
    const DTTM = '-1909263090'
    const line = (cells: string[], mark = '') => String.raw`\trowd\cellx2000\cellx4000 ` + cells.map((c) => `{${c}\\cell }`).join('') + String.raw`{${mark}\trowd\cellx2000\cellx4000\row }`
    const body = line(['Desk', '1']) + line(['Chair', '2'], String.raw`\revised\revauth1\revdttm${DTTM}`) + line(['Lamp', '3'], String.raw`\deleted\revauthdel2\revdttmdel${DTTM}`)
    const file = String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}{\*\revtbl{Unknown;}{Ann;}{Bob;}}` + '\n' + String.raw`\pard\intbl ${body}\pard after\par}`
    const { xml, ...left } = await decided(() => rtfToDocx(bytesOf(file)))
    expect(xml.match(/<w:trPr><w:(ins|del) /g)).toEqual(['<w:trPr><w:ins ', '<w:trPr><w:del '])
    expect(left).toEqual(expected)
  })
})

describe('DOC: text one put in and another took out (#1634)', () => {
  test('is in neither the accepted nor the rejected text', async () => {
    const { xml, ...left } = await decided(
      doc((d) => d.p([{ text: 'The fee is 100 ' }, { text: 'per month ', c: C.rmIns(0) }, { text: 'plus tax ', c: [...C.rmIns(0), ...C.rmDel(1)] }, { text: 'more ', c: [...C.rmIns(0), ...C.rmDel(1), ...C.bold()] }, { text: 'for each user.' }])),
    )
    expect(left).toEqual({ accepted: ['The fee is 100 per month for each user.'], rejected: ['The fee is 100 for each user.'] })
    // (runs with the same two marks share them)
    expect(xml).toMatch(/<w:ins [^>]*w:author="Ann"[^>]*><w:del [^>]*w:author="Bob"[^>]*><w:r>.*?plus tax .*?<\/w:r><w:r>.*?more .*?<\/w:r><\/w:del><\/w:ins>/)
  })

  test('a field in it', async () => {
    const { rejected, xml } = await decided(doc((d) => d.p([{ text: 'a' }, ...d.field('REF x', 'result', [...C.rmIns(0), ...C.rmDel(1)]), { text: 'b' }])))
    expect(rejected).toEqual(['ab'])
    expect(xml).toContain('<w:delInstrText')
  })
})
