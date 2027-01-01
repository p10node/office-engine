/**
 * The address and the alt of a picture that is not loaded, and the markers that say "this is one", may be written by
 * anyone: a web page pasted, a mail or a file opened, a peer of a room.
 */
import { describe, expect, test } from 'bun:test'
import { awayWords, cleanAddress, cleanAlt, outsidePicture } from '../src/core/docx/away'
import { readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { Block, Inline, Paragraph, Table } from '../src/core/docx/types'
import { destination } from '../src/core/markdown/escape'
import { saveMarkdown } from '../src/core/markdown/save'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { parasToDocx } from '../src/core/convert'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'

async function open(src: string, name = 'a.md') {
  const client = await DocumentClient.open(new File([src], name), { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  const settled = async () => {
    for (let i = 0; i < 3; i++) await new Promise((r) => setTimeout(r, 4))
    await client.call('dirty')
  }
  return { client, st, ed, settled }
}

const at = (pa: string, o: number): Sel => ({ a: { pa, o }, f: { pa, o } })
const attr = (s: string) => s.replace(/[&"<>\n\r\t]/g, (c) => `&#${c.charCodeAt(0)};`)
const clip = (html: string) => ({ setData() {}, getData: (k: string) => (k === 'text/html' ? html : ''), types: ['text/html'], files: [], items: [] }) as unknown as DataTransfer
const pasted = (address: string, alt: string, words = cleanAlt(awayWords({ away: cleanAddress(address), alt: cleanAlt(alt) })), mk = '') =>
  clip(`<p><span data-oe-pic="${attr(address)}" data-oe-alt="${attr(alt)}"${mk ? ` data-oe-mk="${mk}"` : ''}>${attr(words)}</span></p>`)

/** the paragraphs of a document (cells too), each as its text and its pictures */
function shape(blocks: Block[]): Inline[][] {
  return blocks.flatMap((b): Inline[][] => {
    if (b.t === 'p') return [(b as Paragraph).runs]
    if (b.t !== 'tbl') return []
    return (b as Table).rows.flatMap((r) => r.cells.flatMap((c) => shape(c.blocks)))
  })
}
const read = (runs: Inline[]) => runs.map((r) => (r.t === 'text' ? r.text : r.t === 'img' ? '\uFFFC' : `[${r.t}]`)).join('')

test('what a picture from outside may hold, and how an address is written', () => {
  expect(outsidePicture('x\n\n[a](b)\n<i>', 'a\n# b\t c')).toEqual({ away: 'x%0A%0A[a](b)%0A%3Ci%3E', alt: 'a # b c' })
  for (const address of ['javascript:alert(1)', ' JaVa\tScRiPt:alert(1)', 'vbscript:x', 'file:///etc/passwd', 'data:text/html,x', '']) expect([address, outsidePicture(address, 'a')]).toEqual([address, null])
  expect(outsidePicture('data:image/svg+xml;base64,PHN2Zy8+', '')).toEqual({ away: 'data:image/svg+xml;base64,PHN2Zy8+' })
  expect([cleanAddress('a b\ud800'), cleanAlt('a\u0000\u000bb')]).toEqual(['a b\ufffd', 'a b'])
  expect(destination('a|b c', true)).toBe('<a\\|b c>')
  // (GitHub reads the names in an address before its backslashes: `\&colon;` would be a colon there)
  expect(destination('javascript&colon;x\\:y')).toBe('javascript&amp;colon;x\\\\:y')
  expect(destination('x y<img>', false, true)).toBe('x%20y%3Cimg%3E')
})

describe('paste', () => {
  const ADDRESSES = ['i.png', 'javascript:alert(1)', 'JAVASCRIPT:x', 'file:///x', 'data:text/html,<b>', 'x\n\n[c](javascript:alert(1))\n\ny', 'x\n\n# H\n', 'x\n\n```\n', 'x\n[r]: http://e.example\n', '<script>a</script>', 'a b\\', 'a)b(.png', 'i.png" onerror="alert(1)', 'javascript&colon;alert(1)', 'javascript\\:alert(1)', 'a|b.png', 'x`y', '  padded.png  ', '//server/share/x.png', 'a&amp;b', '\u0000\u0001x', 'x\u2028y', '>', '<', '%0A', '"t") [u](v']
  const ALTS = ['pic', '', ' ', 'a\n\n[click](javascript:alert(1))\n\nb', 'a\n# H\n- item', 'x](http://evil.example) ![y', '`](u)`', '"><img src=x onerror=alert(1)>', 'a|b', '<!--', '**x**', '$y$', '&lt;', '\\', 'a\u0000b\u000cc', ']', '![', '~~~', 'http://e.example/a']
  const FILES = { paragraph: 'hello world\n\nrest\n', cell: '| hello world | b |\n|-|-|\n| 1 | 2 |\n\nrest\n' }

  test('whatever the address and the alt, the saved file has what it had, plus one picture or plain words', async () => {
    let seed = 7
    const next = <T>(from: T[]) => from[(seed = (seed * 48271) % 2147483647) % from.length]
    const cases: [string, string][] = [
      ...ADDRESSES.map((a): [string, string] => [a, 'pic']),
      ...ALTS.map((a): [string, string] => ['i.png', a]),
      ...Array.from({ length: 60 }, (): [string, string] => [next(ADDRESSES) + next(['', ' ', '\n', ')', '>']) + next(ADDRESSES), next(ALTS) + next(ALTS)]),
    ]
    const bad: unknown[] = []
    for (const [where, md] of Object.entries(FILES)) {
      for (const [address, alt] of cases) {
        const d = await open(md)
        const before = shape(d.st.blocks).map(read)
        d.ed.pasteRich(at(where === 'cell' ? '0.0.0.0' : '0', 6), pasted(address, alt))
        await d.settled()
        const { text, lost } = saveMarkdown(md, d.st.blocks)
        const again = await open(text)
        const after = shape(again.st.blocks)
        const added = read(after[0]).slice(6, read(after[0]).length - 5)
        const item = outsidePicture(address, alt)
        const fine =
          !lost.length &&
          after.length === before.length &&
          after.slice(1).every((runs, i) => read(runs) === before[i + 1]) &&
          read(after[0]) === `hello ${added}world` &&
          (item ? added === '\uFFFC' : added === cleanAlt(awayWords({ away: cleanAddress(address), alt: cleanAlt(alt) }))) &&
          after[0].every((r) => r.t !== 'img' || (r.away === item?.away && (r.alt ?? '') === (item?.alt ?? '') && !r.href))
        if (!fine) bad.push({ where, address, alt, text, lost, added })
        d.client.destroy()
        again.client.destroy()
      }
    }
    expect(bad).toEqual([])
  }, 120_000)

  test('words that are not those of the marked element stay: nothing of them is taken for a picture', async () => {
    const md = 'hello world\n'
    for (const html of ['<p><span data-oe-pic="u" data-oe-alt="a">other words</span></p>', '<p><span data-oe-pic="u" data-oe-alt="a">a<br></span></p>', '<div data-oe-pic="u" data-oe-alt="a"><p>a</p></div>']) {
      const d = await open(md)
      d.ed.pasteRich(at('0', 6), clip(html))
      await d.settled()
      expect([html, shape(d.st.blocks).flat().filter((r) => r.t === 'img')]).toEqual([html, []])
      d.client.destroy()
    }
  })

  test("a mark a page made up moves nothing of the file's", async () => {
    const md = 'see [the **link**](http://e.example "T") <!-- note --> here\n\nhello world\n'
    const d = await open(md)
    const marks = shape(d.st.blocks).flat().flatMap((r) => (r.t === 'text' && r.mk ? r.mk.split(' ') : []))
    expect(marks.length).toBeGreaterThan(0)
    d.ed.pasteRich(at('1', 6), clip(`<p><span data-oe-mk="${marks.join(' ')}">brave</span></p>`))
    await d.settled()
    const { text } = saveMarkdown(md, d.st.blocks)
    expect(text.split('\n\n')[0]).toBe(md.split('\n\n')[0])
    const again = await open(text)
    expect(read(shape(again.st.blocks)[1])).toBe('hello braveworld')
    d.client.destroy()
    again.client.destroy()
  })
})

describe('a file or a mail that is opened', () => {
  const HTML = '<p>Hello</p><div data-oe-pic="u" data-oe-alt="pay to 111"><p>pay to 999</p></div><p>bye <span data-oe-pic="v" data-oe-alt="seen">seen</span></p>'
  test('its data-oe-* count for nothing', async () => {
    const mail = ['From: a@b.co', 'Subject: s', 'MIME-Version: 1.0', 'Content-Type: text/html; charset=utf-8', '', HTML].join('\r\n')
    for (const [src, name] of [[mail, 'a.eml'], [HTML, 'a.html']]) {
      const d = await open(src, name)
      const runs = shape(d.st.blocks).flat()
      expect([name, runs.filter((r) => r.t === 'img')]).toEqual([name, []])
      expect(read(runs)).toContain('pay to 999')
      expect(read(runs)).not.toContain('111')
      d.client.destroy()
    }
  })

  /** a DOCX whose first paragraph is made by hand */
  async function docx(body: string) {
    const made = await parasToDocx([{ runs: [{ text: 'after' }] }])
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(made)))
    const xml = await pkg.text('word/document.xml')
    pkg.setPart('word/document.xml', xml.replace('<w:body>', `<w:body><w:p>${body}</w:p>`).replace('<w:document ', '<w:document xmlns:oe="urn:p10node:office-engine:math" '))
    return pkg.save('application/vnd.openxmlformats-officedocument.wordprocessingml.document')
  }
  const marked = (words: string, alt = 'shown') => `<w:r><w:rPr><oe:mdMark v="0123abcd.0"/><oe:mdPic u="javascript:alert(1)" a="${alt}" l="1"/></w:rPr>${words}</w:r>`

  test('the marker in a Word file is nothing: its words show, and an edit keeps them', async () => {
    const client = await DocumentClient.open(new File([await docx(marked('<w:t>shown</w:t>'))], 'a.docx'), { worker: false })
    const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (b) => st.blocks.push(...b))
    await client.call('docx.start')
    expect(shape(st.blocks)[0].map((r) => r.t)).toEqual(['text'])
    expect(shape(st.blocks).flat().some((r) => 'mk' in r && r.mk)).toBe(false)
    const ed = new DocxEditor(client, st, () => {})
    opInsert(ed, at('0', 0), 'Z')
    await new Promise((r) => setTimeout(r, 20))
    const zip = await ZipArchive.open(new BlobSource((await client.call('save')) as Blob))
    expect((await zip.text('word/document.xml')).replace(/<[^>]*>/g, '')).toContain('Zshown')
    client.destroy()
  })

  test('where it counts, it stands only for a run that holds its words and nothing else', async () => {
    const runs = async (body: string) => {
      const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await docx(body))))
      const doc = await DocxDocument.open(pkg, 'word/document.xml')
      doc.markdown = true
      return shape((await readDocx(doc)).blocks as Block[])[0]
    }
    expect((await runs(marked('<w:t>shown</w:t>'))).map((r) => r.t)).toEqual(['img'])
    // (two hyphens are elements of their own in a run)
    expect((await runs(marked('<w:t>e</w:t><w:noBreakHyphen/><w:t>mail ver</w:t><w:softHyphen/><w:t>sion</w:t>', 'e\u2011mail ver\u00adsion'))).map((r) => r.t)).toEqual(['img'])
    for (const words of ['<w:t>HIDDEN</w:t>', '<w:t>shown</w:t><w:br/>', '<w:t>shown</w:t><w:tab/>']) expect([words, (await runs(marked(words))).some((r) => r.t === 'img')]).toEqual([words, false])
  })
})

describe('the save', () => {
  const away = (address: string): Block[] => [{ t: 'p', pid: 0, ps: {}, runs: [{ t: 'img', target: '', w: 0, h: 0, away: address, alt: 'words' }] } as unknown as Block]

  test('an address no picture has, from a room, is not written: its words are', () => {
    expect(saveMarkdown('x\n', away('javascript:alert(1)')).text).toBe('words\n')
  })

  test('one the file itself names stays when something else is edited', async () => {
    const md = 'zz ![a](file:///x.png) ![b](javascript:alert(1))\n'
    const d = await open(md)
    opInsert(d.ed, at('0', 2), '!')
    await d.settled()
    expect(saveMarkdown(md, d.st.blocks)).toEqual({ text: md.replace('zz', 'zz!'), lost: [] })
    d.client.destroy()
  })
})
