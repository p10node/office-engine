/**
 * A room: one person changes a link written as a HYPERLINK field that holds an object, another types in the same
 * paragraph, and the first one undoes. The field comes back whole, and the object is there once.
 */
import { describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { opDelete, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { wordPart } from './docx-builder'
import { field, p, run } from './docx-holds'
import { docxRoom } from './docx-room'
import { problems } from './docx-valid'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
const PARTS = {
  files: { 'word/media/p.png': PNG, 'word/footnotes.xml': wordPart('footnotes', [1, 2, 3].map((n) => `<w:footnote w:id="${n}"><w:p><w:r><w:t>Note ${n}.</w:t></w:r></w:p></w:footnote>`).join('')) },
  rels: `<Relationship Id="rIdF" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdP" Type="${REL}/image" Target="media/p.png"/>`,
  types: '<Default Extension="png" ContentType="image/png"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
}
const symbol = (code = 'F0FE') => `<w:r><w:sym w:font="Wingdings" w:char="${code}"/></w:r>`
const equation = (x = 'x') => `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>${x}</m:t></m:r></m:oMath>`
const note = (id = 1) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`
const drawn = '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:rect id="r" style="width:40pt;height:20pt" fillcolor="red"/></w:pict></w:r>'
const picture = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="254000" cy="127000"/><wp:docPr id="1" name="p"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdP"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="127000"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const INSIDE = {
  'a picture': picture,
  'a drawn shape': drawn,
  'a symbol': symbol(),
  'an equation': equation(),
  'a footnote mark': note(),
  'a page number': field('PAGEREF _Toc1', run('7')),
  'a word and a symbol': run('one') + symbol(),
  'a symbol and a word': symbol() + run('one'),
  'two symbols': symbol() + symbol('F0A8'),
}
const link = (inside: string) => field('HYPERLINK "https://old.example/a"', inside)

/** each paragraph as it reads: `{b}` `{i}` `{s}` `{e}` for the parts of a field, `[…]` for what else is no text, `<…>` what is a w:hyperlink */
const reads = (blocks: Block[]) =>
  blocks.map((b) => {
    if (b.t !== 'p') return ''
    const field: boolean[] = []
    const out = b.runs.map((r) => {
      if (r.t === 'shape' && !r.w) {
        if (r.fc === 'b') field.push(true)
        else if (r.fc === 'e') field.pop()
        return `{${r.fc ?? 'i'}}`
      }
      const x = r.t === 'text' ? r.text : `[${r.t}${r.t === 'ref' ? ` ${r.text}` : ''}]`
      return !field.length && (r.t === 'text' || r.t === 'img' ? r.href : r.t !== 'field' && r.lk) ? `<${x}>` : x
    })
    return out.join('').replaceAll('><', '')
  })

const at = (o: number, f = o): Sel => ({ a: { pa: '0', o }, f: { pa: '0', o: f } })

async function open(body: string) {
  const room = await docxRoom(body, reads, PARTS)
  for (const c of [room.a, room.b]) c.ed.input.sel = () => c.ed.input.lastSel
  type Copy = typeof room.a
  const text = (c: Copy) => runsText((c.blocks[0] as Block & { t: 'p' }).runs as RRun[])
  const type = (c: Copy, o: number, letter: string) => opInsert(c.ed, (c.ed.input.lastSel = at(o)), letter)
  /** what the two hold, each a file Word opens, with what the fields of it do */
  const shows = async () => {
    const [first] = (await room.shows()) as string[]
    const files = [await room.a.xml(), await room.b.xml()]
    for (const xml of files) expect(problems(xml)).toEqual([])
    const [codes, same] = files.map((xml) => xml.match(/HYPERLINK|PAGEREF/g)?.join(' ') ?? '')
    expect(same).toBe(codes)
    return { text: first, codes }
  }
  return { ...room, text, type, shows }
}

describe('undo in a paragraph someone else typed in since, of a change of a link', () => {
  for (const [name, inside] of Object.entries(INSIDE))
    test(`that is a field of ${name}`, async () => {
      for (const url of ['https://new.example/b', null])
        for (const end of [true, false]) {
          const { a, b, text, type, shows } = await open(p(run('See '), link(inside), run(' now')) + p(run('End')))
          const was = await shows()
          expect(was.codes).toStartWith('HYPERLINK')
          await b.ed.setLink(url, (b.ed.input.lastSel = at(text(b).length - ' now'.length - 1)))
          const made = await shows()
          expect(made.codes).toBe(was.codes.replace(/HYPERLINK ?/, ''))
          type(a, end ? text(a).length : 0, 'Z')
          const typed = (x: typeof was) => ({ ...x, text: end ? `${x.text}Z` : `Z${x.text}` })
          expect(await shows()).toEqual(typed(made))
          for (const [step, want] of [['undo', was], ['redo', made], ['undo', was]] as const) {
            b.ed[step]()
            expect(await shows()).toEqual(typed(want))
          }
        }
    })

  test('with links beside it: only that one', async () => {
    const { a, b, type, shows } = await open(p(run('See '), link(symbol()), link(symbol('F0A8')), symbol('F0A7'), link(equation()), run(' now')))
    const was = await shows()
    await b.ed.setLink(null, (b.ed.input.lastSel = at(13)))
    const made = await shows()
    expect([was.codes, made.codes]).toEqual(['HYPERLINK HYPERLINK HYPERLINK', 'HYPERLINK HYPERLINK'])
    type(a, 4, 'Z')
    await shows()
    for (const [step, want] of [['undo', was], ['redo', made]] as const) {
      b.ed[step]()
      expect(await shows()).toEqual({ ...want, text: want.text.replace('See ', 'See Z') })
    }
  })

  test('a formula pasted from a web page goes and comes back, though its text was another until it was written', async () => {
    const { a, b, type, shows } = await open(p(run('One two')))
    const was = await shows()
    const html = '<p>see <math><mfrac><mi>a</mi><mi>b</mi></mfrac></math> there</p>'
    b.ed.pasteRich((b.ed.input.lastSel = at(3)), { files: [], getData: (k: string) => (k === 'text/html' ? html : '') } as unknown as DataTransfer)
    const made = await shows()
    expect(made.text).not.toBe(was.text)
    type(a, 0, 'Z')
    await shows()
    for (const [step, want] of [['undo', was], ['redo', made], ['undo', was]] as const) {
      b.ed[step]()
      expect(await shows()).toEqual({ ...want, text: `Z${want.text}` })
    }
  })

  test('links given and taken off, text typed and deleted, undone and redone by both in any order', async () => {
    const body = p(run('See '), link(run('one') + symbol('F0A1')), link(drawn), run(' and '), link(field('PAGEREF _Toc1', run('7')) + symbol('F0A2')), symbol('F0A3'), link(equation()), note(), run(' now'))
    for (let seed = 1; seed <= 10; seed++) {
      let s = seed
      // (mulberry32)
      const random = (n: number) => {
        let x = (s = (s + 0x6d2b79f5) | 0)
        x = Math.imul(x ^ (x >>> 15), x | 1)
        x ^= x + Math.imul(x ^ (x >>> 7), x | 61)
        return ((x ^ (x >>> 14)) >>> 0) % n
      }
      const { a, b, text, type, shows } = await open(body)
      const did: string[] = []
      for (let step = 0; step < 14; step++) {
        const c = random(2) ? a : b
        const o = random(text(c).length + 1)
        const sel = (c.ed.input.lastSel = at(o, Math.min(text(c).length, o + random(5))))
        const what = ['type', 'new', 'off', 'delete', 'undo', 'undo', 'undo', 'redo', 'redo'][random(9)]
        did.push(`${c === a ? 'Ann' : 'Bob'} ${what} ${sel.a.o}-${sel.f.o}`)
        if (what === 'type') type(c, o, 'Z')
        else if (what === 'delete') opDelete(c.ed, sel)
        else if (what === 'undo' || what === 'redo') c.ed[what]()
        else await c.ed.setLink(what === 'new' ? `https://new.example/${step}` : null, sel)
        const now = await shows().catch((e) => Promise.reject(new Error(`seed ${seed}: ${did.join(', ')}: ${e.message}`)))
        const twice = (now.text.match(/\[.*?\]/g) ?? []).filter((x, i, all) => all.indexOf(x) !== i)
        expect([seed, did, twice]).toEqual([seed, did, []])
      }
    }
  })
})
