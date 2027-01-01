/** What Word, Excel and web pages say of pasted text: a heading's style, names of colors, no-break spaces, alignment, a style sheet (#344) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { htmlToParas } from '../src/core/html'
import { saveHtml } from '../src/core/htmlcheck'
import { saveMarkdown } from '../src/core/markdown/save'
import type { Paragraph } from '../src/core/docx/types'
import { docxBodyHtml } from '../src/react/file/text'
import { bareDocx, para } from './docx-builder'
import { caret, load, tableAt, textOf } from './docx-table-harness'

type D = Awaited<ReturnType<typeof load>>
const docs: D[] = []
afterEach(() => docs.splice(0).forEach((d) => d.close()))

const give = (d: D, html: string, pa: string, o = 0) => d.ed.pasteRich(caret(pa, o), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
async function pasted(html: string, body = para(''), pa = '0', o = 0, parts = {}) {
  const d = await load(await bareDocx(body, parts))
  docs.push(d)
  // (as the page does: what styles the document has comes with its first answer)
  d.ed.styles = (d as unknown as { meta?: { styles: [] } }).meta?.styles ?? []
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  give(d, html, pa, o)
  await Bun.sleep(5)
  await d.settle()
  return d
}
/** each paragraph: alignment | text and look */
const look = (d: D) => d.blocks.map((b) => (b.t === 'p' ? `${b.ps.align ?? ''}|${(b as Paragraph).runs.map((r) => (r.t === 'text' ? r.text + [r.s.b ? 'b' : '', r.s.i ? 'i' : '', r.d?.color ?? '', r.s.hl ?? '', r.d?.sz ?? ''].filter(Boolean).map((x) => `<${x}>`).join('') : r.t)).join('')}` : b.t))
const read = (html: string) => htmlToParas(html, false, { tables: true, paste: true })
const styleOf = (html: string) => read(html).map((p) => p.runs.map((r) => (r.t === 'text' ? { text: r.text, ...r.d } : r.t)))

describe('a heading in a document without the style', () => {
  test('the style is added, once; saved, opened again, undone', async () => {
    const d = await pasted('<h2>Head</h2><p>text</p><h2>Next</h2><h1>One</h1>')
    const xml = await d.xml()
    const ids = [...xml.matchAll(/<w:pStyle w:val="([^"]+)"\/>/g)].map((m) => m[1])
    expect(ids).toEqual(['Heading2', 'Heading2', 'Heading1'])
    expect(d.ed.styles.map((s) => s.canon)).toEqual(expect.arrayContaining(['h1', 'h2']))
    const again = await d.reopen()
    docs.push(again)
    expect(again.blocks.map((b) => (b as Paragraph).ps.outline)).toEqual([1, undefined, 1, 0])
    d.ed.undo()
    await d.settle()
    expect(d.st.blocks.map(textOf)).toEqual([''])
    expect(d.ed.canUndo).toBe(false)
  })
  test('alone into an empty paragraph too; into other text it is text, and no style is made', async () => {
    const d = await pasted('<h3>Head</h3>')
    expect(await d.xml()).toContain('<w:pStyle w:val="Heading3"/>')
    const e = await pasted('<h3>Head</h3>', para('ab'), '0', 1)
    expect(textOf(e.blocks[0])).toBe('aHeadb')
    expect(e.ed.styles.some((s) => s.canon === 'h3')).toBe(false)
  })
})

describe('colors', () => {
  test('by name, in `background` and in <font>; what is no color changes nothing', () => {
    expect(styleOf("<p><span style='color:red'>a</span><span style='background:yellow'>b</span><span style='background:yellow;mso-highlight:yellow'>c</span><font color=navy>d</font><span style='color:windowtext;background:white'>e</span><span style='color:inherit;background:transparent'>f</span></p>")).toEqual([
      [{ text: 'a', color: '#ff0000' }, { text: 'b', hl: '#ffff00' }, { text: 'c', hl: '#ffff00' }, { text: 'd', color: '#000080' }, { text: 'e' }, { text: 'f' }],
    ])
    expect(styleOf('<p><span style="background:url(red.png) no-repeat LightBlue">a</span><span style="background:url(red.png)">b</span></p>')).toEqual([[{ text: 'a', hl: '#add8e6' }, { text: 'b' }]])
  })
  test('in the file', async () => {
    const xml = await (await pasted("<p><span style='color:red'>a</span> <span style='background:yellow'>b</span></p>")).xml()
    expect(xml).toContain('<w:color w:val="FF0000"/>')
    expect(xml).toContain('<w:highlight w:val="yellow"/>')
  })
})

describe('no-break spaces', () => {
  const text = (html: string) => read(html).map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join(''))
  test('stay as many as they are; ordinary ones are one', () => {
    expect(text('<p>A&nbsp;&nbsp;&nbsp;&nbsp;B</p>')).toEqual(['A\u00a0\u00a0\u00a0\u00a0B'])
    expect(text('<p>A &nbsp; \n B&nbsp;C</p>')).toEqual(['A \u00a0 B\u00a0C'])
  })
  test("the spaces Word marks (mso-spacerun) are ordinary ones, all of them", () => {
    expect(text("<p>A<span style='mso-spacerun:yes'>&nbsp;&nbsp; </span>B</p>")).toEqual(['A   B'])
    expect(text("<p><span style='mso-spacerun:yes'>&nbsp;&nbsp; </span>B</p>")).toEqual(['   B'])
    expect(text("<p>A<span style='mso-spacerun:yes'> </span>B</p>")).toEqual(['A B'])
  })
})

describe('alignment', () => {
  const al = (html: string) => read(html).map((p) => p.align ?? '')
  test('of the style, the attribute, what holds the paragraph; a table starts anew', () => {
    expect(al('<p align=center>a</p><p style="text-align:right">b</p><p>c</p><p align="left" style="text-align:justify">d</p>')).toEqual(['center', 'right', '', 'justify'])
    expect(al('<div style="text-align:center"><p>a</p><p style="text-align:start">b</p>c</div><center>d</center><p>e</p>')).toEqual(['center', '', 'center', 'center', ''])
    expect(al('<div align="middle">a</div><p align="char">b</p><h2 align=right>c</h2><ul><li align=center>d</li></ul>')).toEqual(['center', '', 'right', 'center'])
    const [t] = read('<div align=center><table align=center><tr><td>a</td><td align=right>b</td></tr><tr align=center><td>c</td><td style="text-align:left">d<p align=right>e</p></td></tr></table></div>')
    expect(t.table!.map((r) => r.map((c) => c.paras.map((p) => p.align ?? '').join()))).toEqual([['', 'right'], ['center', 'left,right']])
  })
  test('in the document: each as in the page, one that says nothing as the paragraph pasted into', async () => {
    const d = await pasted('<p align=center>mid</p><p>plain</p><p align=right>end</p><p>last</p>', para('was', '<w:jc w:val="both"/>'), '0', 3)
    expect(look(d)).toEqual(['center|wasmid', 'justify|plain', 'right|end', 'justify|last'])
    const jc = (await d.xml()).match(/<w:jc w:val="\w+"\/>/g)
    expect(jc).toEqual(['<w:jc w:val="center"/>', '<w:jc w:val="both"/>', '<w:jc w:val="right"/>', '<w:jc w:val="both"/>'])
    const again = await d.reopen()
    docs.push(again)
    expect(look(again)).toEqual(['center|wasmid', 'justify|plain', 'right|end', 'justify|last'])
    d.ed.undo()
    await d.settle()
    expect(look(d)).toEqual(['justify|was'])
  })
  test('one alone: an empty paragraph takes it, one with text does not', async () => {
    expect(look(await pasted("<p align=center style='text-align:center'>mid</p>"))).toEqual(['center|mid'])
    expect(look(await pasted("<p align=center style='text-align:center'>mid</p>", para('ab'), '0', 1))).toEqual(['|amidb'])
  })
  test('in a right-to-left paragraph: the side of the page', async () => {
    const d = await pasted('<p align=right>a</p><p align=left>b</p>', para('', '<w:bidi/>'))
    // (right is where such a paragraph stands by itself; the file says "right" for the end of its lines)
    expect(d.blocks.map((b) => (b as Paragraph).ps.align)).toEqual([undefined, 'left'])
    expect((await d.xml()).match(/<w:jc w:val="\w+"\/>/g)).toEqual(['<w:jc w:val="right"/>'])
  })
})

describe('a style sheet', () => {
  // (as Excel writes it, shortened)
  const EXCEL = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style><!--table {mso-displayed-decimal-separator:"\\."; mso-displayed-thousand-separator:"\\,";} @page {margin:.75in .7in .75in .7in;} td {padding-top:1px; color:black; font-size:11.0pt; font-weight:400; font-style:normal; text-decoration:none; font-family:Calibri, sans-serif; text-align:general; border:none;} .xl65 {font-weight:700; background:yellow; mso-pattern:black none;} .xl66 {text-align:center; color:red; mso-number-format:"\\#\\,\\#\\#0\\;x";}--></style></head><body><table><tr><td height=20 class=xl65 align=right>7</td><td class=xl66>b</td><td>c</td></tr></table></body></html>`
  test('of Excel: bold, fill, colors and alignment of its cells', async () => {
    const [t] = read(EXCEL)
    expect(t.table![0].map((c) => [c.fill, c.paras[0].align, (c.paras[0].runs[0] as { d: object }).d])).toEqual([
      ['#ffff00', 'right', { b: true, i: false, color: '#000000', sz: 11, font: 'Calibri', hl: '#ffff00' }],
      [undefined, 'center', { b: false, i: false, color: '#ff0000', sz: 11, font: 'Calibri' }],
      [undefined, undefined, { b: false, i: false, color: '#000000', sz: 11, font: 'Calibri' }],
    ])
    const d = await pasted(EXCEL, para('x') + para('y'))
    const cells = tableAt(d.blocks).rows[0].cells.map((c) => c.blocks[0] as Paragraph)
    expect(cells.map((p) => [p.ps.align, p.runs[0].t === 'text' && !!p.runs[0].s.b])).toEqual([['right', true], ['center', false], [undefined, false]])
    expect((await d.xml()).match(/<w:jc w:val="\w+"\/>/g)).toEqual(['<w:jc w:val="right"/>', '<w:jc w:val="center"/>'])
  })
  test("of Word: what a style adds to Word's normal text; the text itself looks as the document's", () => {
    const css = `<style><!-- /* Style Definitions */ p.MsoNormal, li.MsoNormal {margin:0cm; font-size:11.0pt; font-family:"Calibri",sans-serif;} p.MsoQuote {margin:0cm; text-align:center; font-size:11.0pt; font-family:"Calibri",sans-serif; color:#404040; font-style:italic;} h1 {font-size:16.0pt; font-family:"Calibri Light",sans-serif; color:#2F5496; font-weight:normal;} span.Strong1 {font-weight:bold;} a:link {color:blue;} @page WordSection1 {size:612.0pt 792.0pt;} div.WordSection1 {page:WordSection1;}--></style>`
    const html = `${css}<div class=WordSection1><h1>H</h1><p class=MsoNormal>plain <span class=Strong1>strong</span></p><p class=MsoQuote>quote</p></div>`
    expect(styleOf(html)).toEqual([[{ text: 'H' }], [{ text: 'plain ' }, { text: 'strong', b: true }], [{ text: 'quote', i: true, color: '#404040' }]])
    expect(read(html).map((p) => p.align)).toEqual([undefined, undefined, 'center'])
  })
  test('the more exact rule counts, then the later one, and the element’s own style most of all', () => {
    const css = '<style>.a{color:red} p{color:blue;font-style:italic} .b{color:lime} p.a{color:navy} #x{color:teal} @media print{p{font-weight:bold}} div p{font-weight:bold} p:first-child{font-weight:bold}</style>'
    const color = (attrs: string) => styleOf(`${css}<p ${attrs}>t</p>`)[0][0]
    expect(color('')).toEqual({ text: 't', i: true, color: '#0000ff' })
    expect(color('class="a b"')).toEqual({ text: 't', i: true, color: '#000080' })
    expect(color('class="b"')).toEqual({ text: 't', i: true, color: '#00ff00' })
    expect(color('id=x class="a"')).toEqual({ text: 't', i: true, color: '#008080' })
    expect(color('class="b" style="color:#123456;font-style:normal"')).toEqual({ text: 't', i: false, color: '#123456' })
  })
  test('broken ones, and very long ones, are read in no time', () => {
    for (const css of ['p{', '}}}p{color:red}', '/*', '{color:red}', 'p{color:red', '@media{', ',{color:red}']) expect(read(`<style>${css}</style><p>a</p>`).length).toBe(1)
    const many = Array.from({ length: 20000 }, (_, i) => `.c${i}{color:red;font-weight:bold}`).join('')
    const t0 = performance.now()
    const out = read(`<style>${many}</style>${Array.from({ length: 5000 }, (_, i) => `<p class="c${i} d">a</p>`).join('')}`)
    expect(out.length).toBe(5000)
    expect(performance.now() - t0).toBeLessThan(3000)
  })
})

describe('while changes are tracked', () => {
  const three = '<p style="text-align:center">x</p><p style="text-align:right">y</p><h3 style="text-align:center">z</h3>'
  const [sheet, plain] = [para('ab', '<w:jc w:val="both"/>'), 'justify|']
  const tracked = async (o: number, accept: boolean, body = sheet, f = o) => {
    const d = await load(await bareDocx(body))
    docs.push(d)
    d.ed.styles = (d as unknown as { meta?: { styles: [] } }).meta?.styles ?? []
    d.ed.input.sel = () => d.ed.input.lastSel
    d.ed.input.readSel = () => null
    d.ed.setTracking(true)
    d.ed.pasteRich({ a: { pa: '0', o }, f: { pa: '0', o: f } }, { files: [], getData: (t: string) => (t === 'text/html' ? three : '') } as unknown as DataTransfer)
    await Bun.sleep(5)
    await d.settle()
    const again = await d.reopen()
    docs.push(again)
    again.ed.review(accept, true)
    await again.settle()
    return look(again)
  }
  test('rejected, the paragraph pasted into is as it was, wherever the caret stood', async () => {
    for (const [o, f] of [[0, 0], [1, 1], [2, 2], [0, 2], [0, 1], [1, 2]]) expect([o, f, await tracked(o, false, sheet, f)]).toEqual([o, f, [`${plain}ab`]])
    expect(await tracked(0, false, para('', '<w:jc w:val="both"/>'))).toEqual([plain])
  })
  test('accepted, what is a paragraph of its own has its alignment', async () => {
    expect(await tracked(0, true)).toEqual(['center|x', 'right|y', `${plain}zab`])
    // (the last line ends with the mark the paragraph had, which stays: rejected, it is the paragraph again)
    expect(await tracked(1, true)).toEqual([`${plain}ax`, 'right|y', `${plain}zb`])
    // (in an empty one all stand before it, and it stays, as in Word)
    expect(await tracked(0, true, para(''))).toEqual(['center|x', 'right|y', 'center|z', '|'])
  })
})

test('mails and HTML in a document are read without the sheets of a paste, with the alignment (#1363) and the names of colors (#1364)', () => {
  const html = '<style>p{color:red}</style><p align=center style="background:yellow">A&nbsp;&nbsp;B</p>'
  const look = { hl: '#ffff00' }
  expect(htmlToParas(html, false, { tables: true })).toEqual([{ runs: [{ t: 'text', text: 'A B', s: look, d: look, href: undefined }], align: 'center', heading: undefined, list: undefined, level: undefined }] as never)
})

test('in a room both have the heading, its style and the alignment', async () => {
  const src = await bareDocx(para('one') + para(''))
  const hub = new CollabHub()
  const all = await Promise.all(
    ['A', 'B'].map(async (name) => {
      const e = await load(src)
      registerHost(e.client, 'docx', { editor: e.ed, st: e.st })
      return { ...e, collab: startCollab(e.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } }) }
    }),
  )
  const quiet = async () => {
    for (let i = 0; i < 2000; i++) {
      await new Promise((r) => setTimeout(r, i < 10 ? 2 : 1))
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.session.rev === all[0].collab.session.rev && !x.ed.busy && x.collab.pending === 0 && x.collab.status === 'live')) return
    }
    throw new Error('did not settle')
  }
  await quiet()
  const [a, b] = all
  give(a, '<h2 align=center>Head</h2><p><span style="color:red">text</span></p>', '1')
  await Bun.sleep(5)
  await quiet()
  expect(b.blocks.map(textOf)).toEqual(['one', 'Head', 'text'])
  expect((b.blocks[1] as Paragraph).ps.align).toBe('center')
  const xml = await a.xml()
  expect(xml).toContain('<w:pStyle w:val="Heading2"/>')
  expect(await b.xml()).toBe(xml)
  all.forEach((x) => (x.collab.close(), x.close()))
})

describe('a document of another kind shows what its save writes', () => {
  const PAGES: Record<string, string> = {
    heading: '<h2>Head</h2><p>text</p>',
    'a heading alone': '<h3>Head</h3>',
    colors: "<p><span style='color:red'>red</span> <span style='background:yellow'>mark</span></p><p>x</p>",
    spaces: '<p>A&nbsp;&nbsp;&nbsp;&nbsp;B</p><p>x</p>',
    centered: '<p align=center>mid</p><p style="text-align:right">r</p><p>x</p>',
    justified: '<p style="text-align:justify">j</p><p>x</p>',
    'the last one centered': '<p>x</p><p align=center>mid</p>',
    'one of its own in a centered box': '<div align=center><p>c</p><p align=left>l</p></div>',
    'a centered heading, a centered item': '<h2 align=center>Head</h2><ul><li align=center>it</li></ul><p>x</p>',
    'the cells of a table': '<table><tr><td align=right>a</td><td style="text-align:center">b</td><td align=justify>c</td></tr><tr><td>1</td><td>2</td><td><p align=right>x</p><p align=center>y</p></td></tr></table>',
    'a style sheet': '<style>.q{font-style:italic;color:#404040;text-align:center;font-size:20pt;font-family:Georgia}</style><p class=q>quote</p><p>x</p>',
  }
  const shown = (blocks: any[]): string[] =>
    blocks.flatMap((b) => {
      if (b.t === 'tbl') return b.rows.map((r: any) => r.cells.map((c: any) => shown(c.blocks).join('/')).join(' | '))
      const lines = b.runs.map((r: any) => (r.t === 'text' ? r.text.split('\n').map((x: string) => `${x}{${[r.s.color, r.s.hl, r.s.i, r.s.sz, r.s.font].join(' ')}}`).join(`/${b.ps.align ?? ''}|`) : r.t)).join('')
      // (the paragraph below a table that ends the text is empty)
      return lines ? [`${b.ps.outline ?? ''}${b.marker?.text ?? ''}${b.ps.align ?? ''}|${lines}`] : []
    })
  for (const [what, html] of Object.entries(PAGES)) {
    for (const [name, src] of [['a.html', '<h1>T</h1>\n<p>here</p>\n<p>end</p>\n'], ['a.md', '# T\n\nhere\n\nend\n']])
      test(`${name}: ${what}`, async () => {
        const d = await load(new File([src], name))
        docs.push(d)
        d.ed.input.sel = () => d.ed.input.lastSel
        d.ed.input.readSel = () => null
        give(d, html, '1', 4)
        await Bun.sleep(5)
        await d.settle()
        const reopen = (text: string) => d.client.call('text.reread', text, name) as Promise<any[]>
        const { text, lost } = name === 'a.html' ? await saveHtml(src, d.st.blocks, (t) => docxBodyHtml([t], new Map(), 'file'), new Map(), reopen) : saveMarkdown(src, d.st.blocks)
        // (Markdown has no colors and one line in a cell: the save names what it leaves out)
        if (name === 'a.html' || !lost.length) expect([lost, shown(await reopen(text))]).toEqual([[], shown(d.blocks)])
        else expect(['colors', 'a style sheet', 'the cells of a table']).toContain(what)
      })
  }
  test('a text file is saved as a Word document, with the alignment of cells', async () => {
    const d = await load(new File(['here\n'], 'a.txt'))
    docs.push(d)
    d.ed.input.sel = () => d.ed.input.lastSel
    d.ed.input.readSel = () => null
    give(d, PAGES['the cells of a table'], '0', 4)
    await Bun.sleep(5)
    await d.settle()
    const again = await d.reopen()
    docs.push(again)
    const row = (x: D) => tableAt(x.blocks).rows[0].cells.map((c) => (c.blocks[0] as Paragraph).ps.align)
    expect([row(d), row(again)]).toEqual([['right', 'center', 'justify'], ['right', 'center', 'justify']])
  })
})

test('pasted paragraph direction survives a save, including a change back to left-to-right', async () => {
  const d = await pasted('<div style="direction:rtl"><p>باب 5.</p><p dir="ltr">קו 3</p><p>דף</p></div><p>סוף</p>')
  const directions = (doc: D) => doc.blocks.map((b) => !!(b as Paragraph).ps.bidi)
  expect(directions(d)).toEqual([true, false, true, false])
  const again = await d.reopen()
  docs.push(again)
  expect(directions(again)).toEqual(directions(d))
  const rtl = await pasted('<p dir="rtl" style="direction:ltr">אב</p>', para('', '<w:bidi/>'))
  expect(directions(rtl)).toEqual([false])
  expect(await rtl.xml()).toContain('<w:bidi w:val="0"/>')
})

test('direction in a pasted table is inherited down to a cell and stops at the table', () => {
  const [table, after] = htmlToParas('<style>.line { direction: rtl }</style><table><tr class="line"><td>ليل</td><td dir="ltr">טל</td></tr></table><p dir="auto">نور</p>', false, { tables: true, paste: true })
  expect(table.table![0].map((c) => c.paras[0].bidi)).toEqual([true, false])
  expect(after.bidi).toBeUndefined()
})
