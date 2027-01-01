/** `em` and `%` are of the size of the text around, and raised text is not made smaller twice (#1785) */
import { describe, expect, test } from 'bun:test'
import { saveHtml } from '../src/core/htmlcheck'
import { htmlToParas } from '../src/core/html'
import { readPage } from '../src/core/plain'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opInsert } from '../src/react/edit/input'
import { docxBodyHtml, pictureData } from '../src/react/file/text'
import { clipHtml, clipRead } from '../src/react/pptx/clipboard'

type Runs = { runs: { t: string; text?: string; s: { sz?: number; va?: string } }[] }[]
/** each text with the size and the place it is given */
const seen = (paras: Runs) => paras.map((p) => p.runs.map((r) => `${r.text}[${[r.s.sz, r.s.va].filter(Boolean).join(' ')}]`).join('')).join(' / ')
const paste = (html: string) => seen(htmlToParas(html, false, { tables: false, paste: true }) as unknown as Runs)
const page = (html: string) => seen(readPage(html).paras as unknown as Runs)
/** as Chrome writes text whose own element was not copied */
const bare = (size: string, text: string) => `<span style="color: rgb(0, 0, 0); font-size: ${size}; font-weight: 400; display: inline !important; float: none;">${text}</span>`

describe('pasted', () => {
  test('the line of the issue, with its paragraph and as Chrome copies it', () => {
    const two = (va: string) => `<span style="font-size:0.6em;vertical-align:${va}">2</span>`
    const want = 'x[18]2[18 sup] H[18]2[18 sub]O[18]'
    expect(paste(`<p style="font-size:18pt">x${two('super')} H${two('sub')}O</p>`)).toBe(want)
    expect(paste(bare('24px', 'x') + two('super') + bare('24px', ' H') + two('sub') + bare('24px', 'O'))).toBe(want)
  })

  test('em and % are of the text around, also one in the other', () => {
    for (const size of ['1.5em', '150%', '1.5EM']) {
      expect(paste(`<p style="font-size:12pt">a <span style="font-size:${size}">b</span></p>`)).toBe('a [12]b[18]')
      expect(paste(`${bare('16px', 'a ')}<span style="font-size:${size}">b</span>`)).toBe('a [12]b[18]')
    }
    expect(paste('<div style="font-size:20px"><p style="font-size:.8em">a <span style="font-size:50%">b <b style="font-size:200%">c</b></span></p></div>')).toBe('a [12]b [6]c[12]')
    // (text of no size is of the document's: so is `1em` of it)
    expect(paste('<p>a<span style="font-size:1em">b</span><span style="font-size:100%">c</span><span style="font-size:2em">d</span></p>')).toBe('a[]b[]c[]d[22]')
    // (no size: as before)
    for (const size of ['larger', 'em', '-1em', '.em', '1.2.3em', '12vw', '0', '0%', '0.1em', '9999%']) expect(paste(`<p style="font-size:12pt"><span style="font-size:${size}">b</span></p>`)).toBe('b[12]')
  })

  test('a size too small or too large for a document is none, as Chrome copies it too; parts are of it', () => {
    for (const size of ['900px', '3px']) {
      expect(paste(`<p style="font-size:${size}">a</p>`)).toBe('a[]')
      expect(paste(bare(size, 'a'))).toBe('a[]')
    }
    expect(paste(`${bare('300px', 'a ')}<span style="font-size:0.1em">b</span>`)).toBe('a []b[22.5]')
  })

  test('in a heading they are of its size, which the document gives it', () => {
    expect(paste('<h1>a <small style="font-size:50%">b</small></h1>')).toBe('a []b[10]')
    expect(paste('<div style="font-size:12pt"><h1 style="font-size:2em">a <span style="font-size:.5em">b</span></h1></div>')).toBe('a [24]b[12]')
  })

  test('raised and lowered text is as large as the text it stands in, whatever smaller size the page gives it', () => {
    for (const size of ['0.6em', '75%', '12px', '9pt'])
      for (const el of [`<sup style="font-size:${size}">2</sup>`, `<span style="font-size:${size};vertical-align:super">2</span>`]) expect(paste(`<p style="font-size:18pt">x${el}</p>`)).toBe('x[18]2[18 sup]')
    expect(paste('<p style="font-size:18pt">x<sup><a style="font-size:.8em">2</a></sup><sup style="font-size:.6em"><b style="font-size:1.2em">3</b></sup></p>')).toBe('x[18]2[18 sup]3[18 sup]')
    // (a larger one counts, and none is given to text that has none)
    expect(paste('<p style="font-size:18pt">x<sup style="font-size:2em">2</sup></p><p>y<sup style="font-size:.6em">3</sup></p>')).toBe('x[18]2[36 sup] / y[]3[sup]')
  })

  test('points inside such an element are its size before it is raised, as Word writes it', () => {
    expect(paste("<p class=MsoNormal><span style='font-size:18.0pt'>x</span><sup><span style='font-size:8.0pt'>2</span></sup></p>")).toBe('x[18]2[8 sup]')
    const own = [{ runs: [{ text: 'x', set: { sz: 18 } }, { text: '2', set: { sz: 8, baseline: 30 } }, { text: '3', set: { sz: 18, baseline: 30 } }], lvl: 0 }]
    expect(clipRead(clipHtml(own))[0].runs.map((r) => [r.set.sz, r.set.baseline])).toEqual([[18, undefined], [8, 30], [18, 30]])
  })

  test('where nothing around says a size: raised text keeps its points, a part of one is left out', () => {
    expect(paste('<span style="font-size:8pt">x</span><span style="font-size:8pt;vertical-align:super">2</span>')).toBe('x[8]2[8 sup]')
    expect(paste('<p>x<sup style="font-size:.6em">2</sup><sup><span style="font-size:75%">3</span></sup></p>')).toBe('x[]2[sup]3[sup]')
  })

  test('PowerPoint: a paragraph whose text has no size is not 149 % of anything', () => {
    const own = (body: string) => `<html><head><meta name=ProgId content=PowerPoint.Slide><style><!--.O {font-size:149%;}--></style></head><body><!--StartFragment-->${body}<!--EndFragment--></body></html>`
    expect(paste(own("<div class=O><span style='font-size:18.0pt'>a</span></div><div class=O>b <span style='font-size:50%'>c</span></div>"))).toBe('a[18] / b []c[5.5]')
  })
})

describe('an HTML file', () => {
  const PAGE = '<html><body style="font-size:12pt"><p style="font-size:1.5em">x<sup style="font-size:.6em">2</sup> <i style="font-size:50%">s</i></p>\n<p>end</p></body></html>'

  test('is read so', () => {
    expect(page(PAGE)).toBe('x[18]2[18 sup] [18]s[9] / end[12]')
  })

  const saving = async (src: string, edit: (editor: any, select: (pa: string, from: number, to?: number) => any) => void) => {
    const client = await DocumentClient.open(new File([src], 'a.html'), { worker: false })
    const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (b: any) => st.blocks.push(...b))
    const done = new Promise<void>((r) => client.on('docx:done', () => r()))
    void client.call('docx.start')
    await done
    const base = (await client.call('plain.source')) as string
    const editor = new DocxEditor(client, st, () => {}) as any
    let sel: any = null
    editor.input.sel = () => sel
    editor.input.restore = (s: any) => void (sel = s)
    edit(editor, (pa, from, to = from) => (sel = { a: { pa, o: from }, f: { pa, o: to } }))
    for (let i = 0; i < 2000 && editor.busy; i++) await new Promise((r) => setTimeout(r, 1))
    const images = await pictureData(st.blocks, () => Promise.reject(new Error('no picture')))
    const out = (await saveHtml(base, st.blocks, (t) => docxBodyHtml([t], images, 'file'), images, (text) => client.call('text.reread', text, 'a.html') as Promise<any>)) as { text: string }
    client.destroy()
    return { text: out.text, shown: letters(st.blocks), read: letters(readPage(out.text).paras.map((p) => ({ t: 'p', ...p }))) }
  }
  /** each letter with its size and place (a page's text of no size has 12, its `<body>`'s) */
  const letters = (blocks: any[]) => blocks.filter((b) => b.t === 'p').map((p) => p.runs.flatMap((r: any) => [...(r.text ?? '')].map((c) => `${c}${r.s.sz ?? 12}${r.s.va ?? ''}`)).join(' '))

  test('typed in, it keeps its own sizes; a size given to raised text is there when it is opened again', async () => {
    const typed = await saving(PAGE, (e, select) => opInsert(e, select('0', 5), '!'))
    expect(typed.text).toBe(PAGE.replace('>s<', '>s!<'))
    expect(typed.read).toEqual(typed.shown)
    const sized = await saving(PAGE, (e, select) => (select('0', 1, 2), e.format({ sz: 8 }, { sz: 8 })))
    expect(sized.read[0]).toBe('x18 28sup  18 s9')
    expect(sized.shown).toEqual(sized.read)
  })

  test('at random: what is shown after an edit is what the saved file reads as', async () => {
    let seed = 1785
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    const size = () => ['1em', '1.5em', '.8em', '120%', '75%', '100%', '14pt', '20px', '0', 'larger', ''][rnd(11)]
    const text = (depth: number): string => {
      const word = 'abcdefgh'.slice(0, 1 + rnd(4))
      if (!depth || !rnd(4)) return word
      const tag = ['span', 'sup', 'b', 'sub', 'span'][rnd(5)], up = tag === 'span' && !rnd(3) ? ';vertical-align:super' : ''
      return `${rnd(2) ? word : ''}<${tag} style="font-size:${size()}${up}">${text(depth - 1)}</${tag}>${rnd(2) ? word : ''}`
    }
    for (let k = 0; k < Number(process.env.OE_ROUNDS ?? 60); k++) {
      const src = `<html><body style="font-size:12pt">${Array.from({ length: 1 + rnd(3) }, () => `<p style="font-size:${size()}">${text(4)}</p>`).join('\n')}</body></html>`
      const { text: out, shown, read } = await saving(src, (e, select) => {
        const n = e.st.blocks[0].runs.reduce((a: number, r: any) => a + (r.text?.length ?? 0), 0), at = rnd(n), sel = select('0', at, at + 1 + rnd(n - at))
        if (rnd(3)) opInsert(e, select('0', at), 'Z')
        else if (rnd(2)) {
          const sz = 7 + rnd(20)
          e.format({ sz }, { sz })
        }
        else e.format({ va: 'sup' }, { va: 'sup' })
        void sel
      })
      expect([src, out, read]).toEqual([src, out, shown])
    }
  }, 60_000)
})
