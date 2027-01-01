/** What a paste from a web page must not add: a line for the browser's last `<br>`, a CSS keyword as a font (#772) */
import { afterEach, describe, expect, test } from 'bun:test'
import { fileParas, htmlToParas, parseHtml, type PastedPara } from '../src/core/html'
import { bareDocx, para } from './docx-builder'
import { closeAll, open, textOf, zipOf } from './odt-check'

afterEach(closeAll)

const lines = (ps: PastedPara[]): string[] => ps.map((p) => (p.table ? `[${p.table.map((r) => r.map((c) => lines(c.paras).join('/')).join('|')).join(';')}]` : p.runs.map((r) => ('text' in r ? r.text : r.t)).join('')))
const paste = (html: string) => htmlToParas(html, false, { tables: true, paste: true })
const MARK = '<br class="Apple-interchange-newline">'

describe('the last <br>', () => {
  for (const [name, html, want] of [
    ['the mark after a paragraph', `<p>one</p>${MARK}`, ['one']],
    ['in the page around it', `<html><body>\n<!--StartFragment--><p>one</p>${MARK}<!--EndFragment-->\n</body></html>`, ['one']],
    ['after Google’s wrapper', `<b style="font-weight:normal"><p>one</p><p>two</p></b>${MARK}`, ['one', 'two']],
    ['after a list', `<ul><li>one</li></ul>${MARK}`, ['one']],
    ['after a table', `<table><tr><td>one</td></tr></table>${MARK}`, ['[one]']],
    ['after text in no block', `one${MARK}`, ['one']],
    ['a <br> without the mark, after a block', '<p>one</p><br>', ['one']],
    ['with a block that holds nothing after it', '<p>one</p><br>\n<p></p> ', ['one']],
    ['an empty line and the mark: the line stays', `<p>one</p><br>${MARK}`, ['one', '']],
    ['an empty paragraph and the mark', `<p>one</p><p><br></p>${MARK}`, ['one', '']],
    ['two lines', '<p>one</p><br><br>', ['one', '\n']],
    ['an empty line between two paragraphs', '<p>one</p><br><p>two</p>', ['one', '', 'two']],
    ['the mark in the middle: an old one of the page, which shows it', `<p>one</p>${MARK}<p>two${MARK}three</p>`, ['one', '', 'two\nthree']],
    ['a no-break space after it', '<p>one</p><br><p>&nbsp;</p>', ['one', '', '\u00a0']],
    ['nothing before it', '<br>', ['']],
    ['nothing before the mark', MARK, ['']],
    ['an empty line in a block of its own, the mark in it', `<p>one</p><p>${MARK}</p>`, ['one', '']],
    ['at the end of a cell: not the end', '<table><tr><td><p>one</p><br></td><td>two</td></tr></table>', ['[one/|two]']],
    ['an empty line in a block of its own', '<div>one</div><div><br></div>', ['one', '']],
  ] as const)
    test(name, () => expect(lines(paste(html))).toEqual([...want]))
  test('a mail and a file have the line, as they show it', () => {
    expect(lines(htmlToParas(`<p>one</p>${MARK}`, false, { tables: true, layout: true }))).toEqual(['one', ''])
    expect(lines(fileParas(parseHtml(`<p>one</p>${MARK}`), { from: new Map() }))).toEqual(['one', ''])
  })
})

describe('the font of a list', () => {
  const font = (css: string, outer = '') => (paste(`<div style="${outer}"><p><span style="${css}">x</span></p></div>`).at(-1)!.runs[0] as { d?: { font?: string } }).d?.font
  for (const [list, want] of [
    ["-apple-system, 'system-ui', 'Segoe UI', Helvetica, Arial, sans-serif", 'Segoe UI'],
    ['system-ui', 'Arial'],
    ['BlinkMacSystemFont, ROBOTO, sans-serif', 'ROBOTO'],
    ['ui-monospace, SFMono-Regular, Menlo', 'SFMono-Regular'],
    ['ui-monospace, monospace', 'Courier New'],
    ['ui-serif, serif', 'Times New Roman'],
    ['sans-serif', 'Arial'],
    ['-apple-system, sans-serif', 'Arial'],
    ["'Times New Roman', serif", 'Times New Roman'],
    ["Calibri", 'Calibri'],
    ["'Foo, Bar', Arial", 'Foo, Bar'],
    ["Serifa, ui", 'Serifa'],
    [', ,', undefined],
    ['inherit', undefined],
    ['var(--font, Arial)', undefined],
  ] as const)
    test(list, () => expect(font(`font-family:${list}`)).toBe(want as string))
  test('what is no list leaves the font around it; <font face>; a file as before', () => {
    expect(font('font-family:inherit', 'font-family:system-ui, Georgia')).toBe('Georgia')
    expect((paste('<font face="system-ui, Verdana">x</font>')[0].runs[0] as { d?: { font?: string } }).d?.font).toBe('Verdana')
    expect((fileParas(parseHtml('<p style="font-family:system-ui, Verdana">x</p>'), { from: new Map() })[0].runs[0] as { d?: { font?: string } }).d?.font).toBe('system-ui')
  })
})

test('in the document: one paragraph, in Segoe UI, and what stood below it', async () => {
  const d = await open(await bareDocx(para('Alpha') + para('') + para('Beta')), {}, 'x.docx')
  const at = { pa: '1', o: 0 }
  const html = `<p style="font-family: -apple-system, &quot;system-ui&quot;, &quot;Segoe UI&quot;, Arial, sans-serif">A plain sentence.</p>${MARK}`
  d.ed.pasteRich((d.ed.input.lastSel = { a: at, f: at }), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await Bun.sleep(2)
  await d.settle()
  expect(d.st.blocks.map((b) => textOf(b as never))).toEqual(['Alpha', 'A plain sentence.', 'Beta'])
  const xml = await (await zipOf((await d.client.call('save')) as Blob)).text('word/document.xml')
  expect([...xml.matchAll(/w:ascii="([^"]*)"/g)].map((m) => m[1])).toEqual(['Segoe UI'])
})

test('a picture a page showed, copied without its bytes, is counted as left out: ours by its key, any `blob:` one, however small (#1166)', () => {
  const read = (img: string) => {
    const pictures = { named: false, left: 0 }
    const runs = htmlToParas(`<p>a ${img} b</p>`, false, { tables: true, paste: true, pictures })[0].runs
    return [pictures.left, runs.map((r) => (r.t === 'text' ? r.text : r.t)).join('')]
  }
  expect(read('<img data-oe-own="k []" src="blob:https://x.example/1" alt="" width="10" height="10">')).toEqual([1, 'a b'])
  expect(read('<img data-oe-own="k []" alt="">')).toEqual([1, 'a b'])
  expect(read('<img src="blob:https://x.example/1" alt="">')).toEqual([1, 'a b'])
  // its alternative text stands for it, and it is still said
  expect(read('<img src="blob:https://x.example/1" alt="Chart">')).toEqual([1, 'a Chart b'])
  // a picture bullet of a slide or a text box is a mark: its alternative text says it
  expect(read('<img data-oe-mark="" src="blob:https://x.example/1" alt="•">')).toEqual([0, 'a • b'])
  // one of the web that only decorates is not missed, as before
  expect(read('<img src="https://x.example/dot.png" alt="">')).toEqual([0, 'a b'])
})
