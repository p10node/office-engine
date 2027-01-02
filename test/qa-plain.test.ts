/**
 * QA 2026-11-18 (Markdown / HTML): a file edited as a document and saved keeps what the document model cannot hold;
 * escapes in Markdown are stable.
 */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { markdownParas } from '../src/core/plain'
import { saveMarkdown } from '../src/core/markdown/save'
import { mergeSource } from '../src/core/plainmerge'
import { Engine } from '../src/core/worker/engine'
import { docxBodyHtml, docxToMarkdown } from '../src/react/file/text'

const enc = (s: string) => new TextEncoder().encode(s)

async function blocksOf(text: string, name: string): Promise<Block[]> {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(enc(text), { name })
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
}

/** types one character at the end of the paragraph reading `text` */
function typeInto(blocks: Block[], text: string, ch = 'X'): void {
  const p = blocks.find((b): b is Paragraph => b.t === 'p' && b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('').includes(text))!
  const run = [...p.runs].reverse().find((r) => r.t === 'text')!
  ;(run as { text: string }).text += ch
}

const saveMd = (src: string, blocks: Block[]) => saveMarkdown(src, blocks).text
const saveHtml = (src: string, blocks: Block[]) => mergeSource(src, blocks, (t) => docxBodyHtml([t])).text

const MD = `---
title: Notes
tags: [a, b]

---

# Title

A plain paragraph with **bold** and a [link](https://example.com).

![logo](https://example.com/logo.png)

| a | b |
| --- | --- |
| 1 | 2 |
| 3 | 4 |

- one
  - nested one
    - nested two
- two

1. first
2. second

\`\`\`ts

const x = 1

console.log(x)
\`\`\`

> a quote
> over two lines

Last paragraph.
`

const HTML = `<!doctype html>
<html><head><meta charset="utf-8"><title>Page</title><style>p{color:red}</style></head>
<body>
<div class="wrap">
<h1>Title</h1>
<p>A plain paragraph with <b>bold</b>.</p>
<table><tr><td>a</td><td>b</td></tr><tr><td>1</td><td>2</td></tr></table>
<ul><li>one<ul><li>nested</li></ul></li><li>two</li></ul>
<pre><code class="language-ts">const x = 1
console.log(x)</code></pre>
<blockquote>a quote</blockquote>
<p><img src="https://example.com/a.png" alt="pic"></p>
<p>Last paragraph.</p>
</div>
</body></html>
`

describe('Markdown / HTML saved after an edit as a document', () => {
  test('markdown: one typed character keeps tables, nested lists, pictures, code, quotes and front matter', async () => {
    const blocks = await blocksOf(MD, 'a.md')
    // not edited: the file as it is
    expect(saveMd(MD, blocks)).toBe(MD)
    typeInto(blocks, 'A plain paragraph')
    const out = saveMd(MD, blocks)
    expect(out).toBe(MD.replace('[link](https://example.com).', '[link](https://example.com).X'))
    for (const keep of ['---\ntitle: Notes\ntags: [a, b]\n\n---', '![logo](https://example.com/logo.png)', '| a | b |\n| --- | --- |\n| 1 | 2 |\n| 3 | 4 |', '- one\n  - nested one\n    - nested two\n- two', '```ts\n\nconst x = 1\n\nconsole.log(x)\n```', '> a quote\n> over two lines']) expect(out).toContain(keep)
  })

  test('markdown: an edit in the last paragraph, a deleted paragraph', async () => {
    const blocks = await blocksOf(MD, 'a.md')
    typeInto(blocks, 'Last paragraph', '!')
    expect(saveMd(MD, blocks)).toBe(MD.replace('Last paragraph.', 'Last paragraph.!'))
    const b2 = await blocksOf(MD, 'a.md')
    const k = b2.findIndex((b) => b.t === 'p' && b.runs.some((r) => r.t === 'text' && r.text.startsWith('A plain')))
    b2.splice(k, 1)
    const out = saveMd(MD, b2)
    expect(out).not.toContain('A plain paragraph')
    expect(out).toContain('| 3 | 4 |')
    expect(out).toContain('---\ntitle: Notes')
  })

  test('markdown: a CRLF file keeps its line breaks', async () => {
    const src = MD.replace(/\n/g, '\r\n')
    const blocks = await blocksOf(src, 'a.md')
    typeInto(blocks, 'A plain paragraph')
    const out = saveMd(src, blocks)
    expect(out.replace(/\r\n/g, '')).not.toContain('\n')
    expect(out).toContain('| 1 | 2 |\r\n')
  })

  test('html: one typed character keeps the markup around', async () => {
    const blocks = await blocksOf(HTML, 'a.html')
    expect(saveHtml(HTML, blocks)).toBe(HTML)
    typeInto(blocks, 'A plain paragraph')
    const out = saveHtml(HTML, blocks)
    for (const keep of ['<!doctype html>', '<style>p{color:red}</style>', '<div class="wrap">', '<table><tr><td>a</td><td>b</td></tr><tr><td>1</td><td>2</td></tr></table>', '<ul><li>one<ul><li>nested</li></ul></li><li>two</li></ul>', '<pre><code class="language-ts">const x = 1\nconsole.log(x)</code></pre>', '<blockquote>a quote</blockquote>', '<p><img src="https://example.com/a.png" alt="pic"></p>', '</div>\n</body></html>']) expect(out).toContain(keep)
    expect(out).toContain('bold')
    expect(out).toContain('X</p>')
    expect(out.length).toBeLessThan(HTML.length + 60)
  })

  test('html: a page of a site (links in a nav, text colored by its container) keeps everything but the paragraph typed in', async () => {
    const page = `<!DOCTYPE html>
<html lang="en">
<head><meta charset="utf-8"><title>Site</title><script>window.tracked = true</script></head>
<body>
<header><nav><a href="/">Home</a> | <a href="/about">About</a></nav></header>
<main>
<div style="color:#999999"> 1 / 5</div>
<p>Read the <a href="/guide">vacation guide </a> before you <em>go</em>.</p>
<a href="/logo" title="a link around a picture that is not shown">
  <img src="/logo.png" alt="">
</a>
<table border="1"><caption>Sales</caption><tr><td>North</td><td>1,280</td></tr></table>
<blockquote><p>Quoted.</p></blockquote>
<pre><code>def hello():
    pass
</code></pre>
<dl><dt>Term</dt><dd>Definition</dd></dl>
<hr>
<p>Edit me</p>
</main>
<footer><p>&copy; 2024 Example</p></footer>
</body>
</html>
`
    const blocks = await blocksOf(page, 'site.html')
    // nothing edited: the file as it was
    expect(saveHtml(page, blocks)).toBe(page)
    typeInto(blocks, 'Edit me')
    const out = saveHtml(page, blocks)
    const lines = new Set(out.split('\n'))
    expect(page.split('\n').filter((l) => !lines.has(l))).toEqual(['<p>Edit me</p>'])
    expect(out).toContain('Edit meX</p>')
    // typing in the nav rewrites its line of links only
    const again = await blocksOf(page, 'site.html')
    typeInto(again, 'Home | About')
    const nav = saveHtml(page, again)
    expect(nav).toContain('<header><nav>')
    expect(nav).toContain('AboutX</a>')
    for (const keep of ['<head><meta charset="utf-8"><title>Site</title><script>window.tracked = true</script></head>', '<table border="1"><caption>Sales</caption><tr><td>North</td><td>1,280</td></tr></table>', '<blockquote><p>Quoted.</p></blockquote>', '<dl><dt>Term</dt><dd>Definition</dd></dl>', '<hr>', '<footer><p>&copy; 2024 Example</p></footer>']) expect(nav).toContain(keep)
  })
})

describe('an HTML file with lists, saved after an edit', () => {
  const marked = (blocks: Block[]) => blocks.flatMap((b) => (b.t === 'p' && b.marker ? [`${b.marker.text} ${b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')}`] : []))

  test('items holding paragraphs (<li><p>) are list items: unedited the file is as it was, an edit stays in its item', async () => {
    const src = '<!doctype html>\n<ul>\n<li><p>one</p></li>\n<li><p>two</p></li>\n</ul>\n<p>bye</p>\n'
    const blocks = await blocksOf(src, 'a.html')
    expect(marked(blocks)).toEqual(['• one', '• two'])
    expect(saveHtml(src, blocks)).toBe(src)
    typeInto(blocks, 'two')
    const out = saveHtml(src, blocks)
    expect(out).toBe(src.replace('two', 'twoX'))
    expect(out).toContain('<p>bye</p>')
  })

  test('the numbers of a list go on after a list inside it', async () => {
    expect(marked(await blocksOf('<ol start="5"><li>five<ul><li>x</li></ul></li><li>six</li></ol>', 'a.html'))).toEqual(['5. five', '◦ x', '6. six'])
    expect(marked(await blocksOf('<ol><li><p>a</p><p>more</p></li><li><p>b</p></li></ol>', 'a.html'))).toEqual(['1. a', '2. b'])
  })

  test('a blank start is no start, and an item left out at the top of the page is counted: the file stays as it is', async () => {
    for (const [src, shown] of [
      ['<ol start=""><li>a</li></ol>\n', ['1. a']],
      ['<ol><li><ol><li>s</li></ol></li><li>b</li></ol>\n', ['1. s', '2. b']],
    ] as const) {
      const blocks = await blocksOf(src, 'a.html')
      expect(marked(blocks)).toEqual([...shown])
      expect(saveHtml(src, blocks)).toBe(src)
    }
  })

  test('headings in list items are not turned into list items', async () => {
    const cards = '<ul>\n<li><h3>Title</h3><p>text</p></li>\n<li><h3>Second</h3><p>bye</p></li>\n</ul>\n'
    const blocks = await blocksOf(cards, 'a.html')
    expect(saveHtml(cards, blocks)).toBe(cards)
    typeInto(blocks, 'bye')
    const out = saveHtml(cards, blocks)
    expect(out).toContain('<h3>Title</h3>')
    expect(out).toContain('<h3>Second</h3>')
    const empty = '<ul>\n<li><h3><img src="http://r/1.png"></h3><b>x</b> y</li>\n</ul>\n<p>bye</p>\n'
    expect(saveHtml(empty, await blocksOf(empty, 'a.html'))).toBe(empty)
  })

  test('an edit in a table that is not closed keeps the head, the comment and the picture', async () => {
    const src = '<!doctype html><html><head><style>x</style></head><body>\n<!--keep-->\n<img src="http://r/1.png">\n<div class="d"><table><tr><td>a</div>\n<p>bye</p>\n</body></html>\n'
    const blocks = await blocksOf(src, 'a.html')
    expect(saveHtml(src, blocks)).toBe(src)
    // (the `</div>` does not end the table it stands in: a browser has all that follows in the cell)
    const table = blocks.find((b) => b.t === 'tbl')!
    typeInto(table.rows[0].cells[0].blocks, 'bye')
    expect(saveHtml(src, blocks)).toBe(src.replace('bye', 'byeX'))
  })
})

describe('Markdown escapes', () => {
  const SRC = 'Not \\*emphasis\\* here, a back\\\\slash, \\_under\\_, \\# hash, \\[x\\](y), \\`tick\\`, \\~\\~no\\~\\~ and \\<tag\\>.\n\n\\# not a heading\n\n1\\. not a list\n'

  async function pass(md: string): Promise<string> {
    return docxToMarkdown(await blocksOf(md, 'a.md'))
  }

  test('md → doc → md → doc … reaches a fixed point after the first pass', async () => {
    const one = await pass(SRC)
    const two = await pass(one)
    const three = await pass(two)
    const four = await pass(three)
    expect(two).toBe(one)
    expect(three).toBe(one)
    expect(four).toBe(one)
    // the text is what the file says, once
    expect(one.length).toBeLessThan(SRC.length + 10)
  })

  test('an escape reads as the character it escapes', async () => {
    const blocks = await blocksOf('\\*not emphasis\\* \\\\ \\_ \\#', 'a.md')
    const text = blocks.flatMap((b) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')) : [])).join('')
    expect(text).toBe('*not emphasis* \\ _ #')
  })
})

describe('QA 2026-11-22 (Markdown): rules, underscores, bold links, alerts', () => {
  const textOf = (blocks: Block[]) => blocks.flatMap((b) => (b.t === 'p' ? [b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')] : []))

  test('a thematic break survives an edit of the paragraph before it or after it, whatever its spelling', async () => {
    for (const rule of ['---', '***', '___', '- - -', ' * * *']) {
      const src = `First para\n\n${rule}\n\nSecond para\n\n${rule}\n\nThird para\n`
      expect(saveMd(src, await blocksOf(src, 'a.md'))).toBe(src)
      for (const edited of ['First', 'Second', 'Third']) {
        const blocks = await blocksOf(src, 'a.md')
        typeInto(blocks, edited)
        expect(saveMd(src, blocks)).toBe(src.replace(`${edited} para`, `${edited} paraX`))
      }
      // a paragraph deleted next to a rule: the rule stays (a rule is a block of its own, the second one)
      const blocks = await blocksOf(src, 'a.md')
      blocks.splice(2, 1)
      expect(saveMd(src, blocks).split('\n').filter((l) => l === rule).length).toBe(2)
    }
  })

  test('a rule with no blank line around it survives an edit next to it', async () => {
    const src = 'First para\n***\nSecond para\n'
    const blocks = await blocksOf(src, 'a.md')
    typeInto(blocks, 'Second')
    expect(saveMd(src, blocks)).toContain('***')
  })

  test('underscores at the edges of a word are emphasis, a lone one inside a word is text', async () => {
    const blocks = await blocksOf('snake_case_name, __bold__, a **b** c and _it_ here', 'a.md')
    const p = blocks[0] as Paragraph
    const look = (k: 'b' | 'i') => p.runs.filter((r) => r.t === 'text' && r.s[k]).map((r) => (r as { text: string }).text)
    expect(textOf(blocks)[0]).toBe('snake_case_name, bold, a b c and it here')
    expect(look('b')).toEqual(['bold', 'b'])
    expect(look('i')).toEqual(['it'])
  })

  // The importer is `mdInline` in src/core/convert.ts (outside the files this fix was allowed to touch): its `__` pass
  // has no word-boundary rule. Once `spans(s, ['**', '__'] …)` there tells `__` from `**` (`__` opens only after a
  // non-word character and closes only before one), this test passes and `.failing` must go.
  test('double underscores inside a word are text', async () => {
    const blocks = await blocksOf('snake__case__name, a__b and __bold__', 'a.md')
    const p = blocks[0] as Paragraph
    expect(textOf(blocks)[0]).toBe('snake__case__name, a__b and bold')
    expect(p.runs.filter((r) => r.t === 'text' && r.s.b).map((r) => (r as { text: string }).text)).toEqual(['bold'])
    // letters of any script are part of the word; a mark at the edge of one still marks
    const vi = (await blocksOf('số_lượng_ớn và tên__biến__ấy, _nghiêng_ và __đậm__', 'a.md'))[0] as Paragraph
    expect(textOf([vi])[0]).toBe('số_lượng_ớn và tên__biến__ấy, nghiêng và đậm')
    expect(vi.runs.filter((r) => r.t === 'text' && (r.s.b || r.s.i)).map((r) => (r as { text: string }).text)).toEqual(['nghiêng', 'đậm'])
  })

  test('snake_case written back stays as typed', async () => {
    const src = 'The snake_case_name and a plain line\n\nTail\n'
    const blocks = await blocksOf(src, 'a.md')
    typeInto(blocks, 'snake_case_name')
    expect(saveMd(src, blocks)).toBe('The snake_case_name and a plain lineX\n\nTail\n')
  })

  test('bold around a link: written with underscores or stars it reads and saves the same', async () => {
    const stars = await blocksOf('**bold [link](https://example.com)** end\n', 'a.md')
    const under = await blocksOf('__bold [link](https://example.com)__ end\n', 'a.md')
    expect(JSON.stringify(under)).toBe(JSON.stringify(stars))
    typeInto(under, 'end')
    const out = saveMd('__bold [link](https://example.com)__ end\n', under)
    // the link keeps its bold, and the line its spelling
    expect(out).toBe('__bold [link](https://example.com)__ endX\n')
    const again = await blocksOf(out, 'a.md')
    const link = (again[0] as Paragraph).runs.find((r) => r.t === 'text' && r.href)!
    expect((link as { s: { b?: boolean } }).s.b).toBe(true)
  })

  const ALERT = 'Before\n\n> [!IMPORTANT]\n> Crucial info\n> second line\n\nAfter\n'

  test('a GitHub alert: unedited it is byte-identical, an edit elsewhere leaves it as it is', async () => {
    expect(saveMd(ALERT, await blocksOf(ALERT, 'a.md'))).toBe(ALERT)
    for (const edited of ['Before', 'After']) {
      const blocks = await blocksOf(ALERT, 'a.md')
      typeInto(blocks, edited)
      expect(saveMd(ALERT, blocks)).toBe(ALERT.replace(edited, `${edited}X`))
    }
  })

  test('a GitHub alert edited inside keeps its marker line and its > prefixes', async () => {
    for (const kind of ['NOTE', 'TIP', 'IMPORTANT', 'WARNING', 'CAUTION']) {
      const src = ALERT.replace('IMPORTANT', kind)
      // (the two lines are one paragraph, as CommonMark reads them: what is typed at its end is on its last line)
      for (const [edited, want] of [['Crucial', '> Crucial info\n> second lineX'], ['second line', '> Crucial info\n> second lineX']]) {
        const blocks = await blocksOf(src, 'a.md')
        typeInto(blocks, edited)
        expect(saveMd(src, blocks)).toBe(`Before\n\n> [!${kind}]\n${want}\n\nAfter\n`)
      }
    }
    // a quote with a blank `>` line and a CRLF file
    const src = 'Intro\r\n\r\n> [!NOTE]\r\n> one\r\n>\r\n> two\r\n\r\nOutro\r\n'
    const blocks = await blocksOf(src, 'a.md')
    typeInto(blocks, 'two')
    expect(saveMd(src, blocks)).toBe(src.replace('> two', '> twoX'))
  })

  test('a quote with a line that goes on without its > (a lazy line): an edit of one line leaves the others as written', async () => {
    const src = 'Before\n\n> first line\nlazy line\n> third line\n\nAfter\n'
    expect(saveMd(src, await blocksOf(src, 'a.md'))).toBe(src)
    for (const edited of ['Before', 'After']) {
      const blocks = await blocksOf(src, 'a.md')
      typeInto(blocks, edited)
      expect(saveMd(src, blocks)).toBe(src.replace(edited, `${edited}X`))
    }
    const shape = textOf(await blocksOf(src, 'a.md'))
    if (shape.includes('third line')) {
      // one paragraph a line: the line edited is written again, the lazy one stays lazy
      const blocks = await blocksOf(src, 'a.md')
      typeInto(blocks, 'third line')
      expect(saveMd(src, blocks)).toBe(src.replace('> third line', '> third lineX'))
      const lazy = await blocksOf(src, 'a.md')
      typeInto(lazy, 'lazy line')
      expect(saveMd(src, lazy)).toBe(src.replace('lazy line', '> lazy lineX'))
    } else {
      // the lines are one paragraph, as CommonMark reads them: what is typed at its end goes on the last line, and every
      // line keeps its prefix, the lazy one none
      const blocks = await blocksOf(src, 'a.md')
      typeInto(blocks, 'first line')
      expect(saveMd(src, blocks)).toBe(src.replace('> third line', '> third lineX'))
    }
  })

  test('a heading or a list item right under a quote is not a line of it', async () => {
    for (const next of ['# Title', '- item', '1. item', '***']) {
      const src = `> quoted\n${next}\n\nAfter\n`
      const blocks = await blocksOf(src, 'a.md')
      typeInto(blocks, 'quoted')
      const out = saveMd(src, blocks)
      expect(out).toContain('quotedX')
      expect(out).not.toContain(`> ${next}`)
    }
  })
})

describe('a Markdown file written back is escaped as its own reader needs, and no more', () => {
  /** the file saved after `!` is typed after "here", as the app saves it */
  const typed = async (src: string, at = 'here') => {
    const blocks = await blocksOf(src, 'a.md')
    typeInto(blocks, at, '!')
    return saveMarkdown(src, blocks).text
  }

  test('a character reference stays one, in an item beside the edited one and in the edited text', async () => {
    expect(await typed('- one &mdash; two\n- edit here\n')).toBe('- one &mdash; two\n- edit here!\n')
    expect(await typed('Price &euro; 5, edit here\n')).toBe('Price &euro; 5, edit here!\n')
    expect(await typed('- &amp; &copy; &nbsp; &#169; AT&T\n- edit here\n')).toBe('- &amp; &copy; &nbsp; &#169; AT&T\n- edit here!\n')
  })

  test('a heading that holds a tag: kept when another paragraph is edited, and an edit of it is saved', async () => {
    for (const heading of ['# <del>old</del> **~~new~~**', '## ![pic](http://e.com/i.png) *w4* **<del>w17</del>** ~~w8~~']) {
      expect(await typed(`${heading}\n\nedit here\n`)).toBe(`${heading}\n\nedit here!\n`)
    }
    const src = '## <del>old</del> name\n\nrest\n'
    const blocks = await blocksOf(src, 'a.md')
    const h = blocks.find((b): b is Paragraph => b.t === 'p' && b.runs.some((r) => r.t === 'text' && r.text.includes('name')))!
    h.runs = h.runs.flatMap((r) => {
      if (r.t !== 'text' || !r.text.includes('name')) return [r]
      const at = r.text.indexOf('name')
      return [{ ...r, text: r.text.slice(0, at) }, { ...r, s: { ...r.s }, text: 'name', href: 'https://example.com' }].filter((x) => x.text)
    })
    const saved = saveMarkdown(src, blocks).text
    // (the line is written again: the struck word with GFM's marks, which say what the tag said)
    expect(saved).toBe('## ~~old~~ [name](https://example.com)\n\nrest\n')
  })

  test('an item that starts like a heading or a list is not escaped', async () => {
    expect(await typed('- # Title\n- + plus\n- - dash\n- 1. one\n- edit here\n')).toBe('- # Title\n- + plus\n- - dash\n- 1. one\n- edit here!\n')
  })

  const HEADINGS = ['**a** b', '***bi*** a', '*a* b', '<strong>a</strong> b', 'a <em>e</em> b', 'a <del>d</del> b', '<u>u</u> b', '**a** *b* <strong>c</strong> <em>d</em> <del>e</del> <u>f</u> g', 'The <strong>API</strong> of it', '__a__ _b_ c', 'a ~~s~~ `c` b', 'x<del>d</del>y']
  test('headings of all six levels that were not edited keep their bytes when another paragraph is edited', async () => {
    for (let level = 1; level <= 6; level++) {
      for (const text of HEADINGS) {
        const heading = `${'#'.repeat(level)} ${text}`
        expect(await typed(`${heading}\n\nedit here\n`)).toBe(`${heading}\n\nedit here!\n`)
      }
    }
  })

  test('a look given to or taken from a word of a heading is saved as main saves it', async () => {
    const restyled = async (src: string, change: (r: Extract<Paragraph['runs'][number], { t: 'text' }>) => void) => {
      const blocks = await blocksOf(src, 'a.md')
      const p = blocks.find((b): b is Paragraph => b.t === 'p' && b.runs.some((r) => r.t === 'text' && r.text.includes('manual')))!
      p.runs = p.runs.flatMap((r) => {
        if (r.t !== 'text' || !r.text.includes('manual')) return [r]
        const at = r.text.indexOf('manual')
        const mid = { ...r, s: { ...r.s }, text: 'manual' }
        change(mid)
        return [{ ...r, text: r.text.slice(0, at) }, mid, { ...r, text: r.text.slice(at + 6) }].filter((x) => x.text)
      })
      return saveMarkdown(src, blocks).text
    }
    expect(await restyled('# Read the manual now\n\nrest\n', (r) => void (r.s.strike = true))).toBe('# Read the ~~manual~~ now\n\nrest\n')
    expect(await restyled('###### Read the manual now\n\nrest\n', (r) => void (r.href = 'https://example.com'))).toBe('###### Read the [manual](https://example.com) now\n\nrest\n')
    expect(await restyled('## Read the ~~manual~~ now\n\nrest\n', (r) => void (r.s.strike = false))).toBe('## Read the manual now\n\nrest\n')
  })

  test('a line that is a marker alone, before a break, is not lost', async () => {
    for (const marker of ['-', '+', '#', '##', '1.', '2)']) {
      const blocks: Block[] = [{ t: 'p', ps: {}, runs: [{ t: 'text', text: `${marker}\nmore text`, s: {} }] }]
      for (const how of [{}, { saved: true }]) expect(markdownParas(docxToMarkdown(blocks, undefined, how)).map((p) => p.runs.map((r) => r.text).join(''))).toEqual([`${marker}\nmore text`])
    }
    // a marker-like character before a hard break written as a backslash is text already: the line stays
    expect(await typed('-\\\nmore here\n')).toBe('-\\\nmore here!\n')
  })

  test('a .html file written back has its own elements and white space around what was typed', async () => {
    const src = '<ol start="3">\n<li>one</li>\n<li>two  spaces</li></ol>\n<p style="text-align:justify">edit here</p>\n<pre>a\n  b</pre>\n'
    const blocks = await blocksOf(src, 'a.html')
    for (const b of blocks as Paragraph[]) for (const r of b.runs) if (r.t === 'text') r.text += '!'
    // only the typed characters are new
    expect(saveHtml(src, blocks)).toBe('<ol start="3">\n<li>one!</li>\n<li>two  spaces!</li></ol>\n<p style="text-align:justify">edit here!</p>\n<pre>a\n  b!</pre>\n')
    expect(docxBodyHtml(blocks)).toContain('<ol start="3">')
  })

  test('a long .html file edited at both ends keeps its head, its comments and what was not edited', async () => {
    const head = '<!doctype html>\n<html><head><meta charset="windows-1251"><script>go()</script></head>\n<body>\n<!-- kept -->\n'
    const middle = Array.from({ length: 2098 }, (_, i) => `<p class="c">paragraph ${i}</p>\n`).join('')
    const src = `${head}<p>first</p>\n${middle}<p>last</p></body></html>\n`
    const saved = (await resaved(src, typedAt('first', 'last'), 'a.html'))!
    expect(saved).toStartWith(`${head}<p>firstX</p>\n`)
    expect(saved).toContain(middle)
    expect(saved).toBe(src.replace('first', 'firstX').replace('last<', 'lastX<'))
  })

  test('the text of a document is literal: what reads as a character reference in it is escaped', () => {
    const blocks: Block[] = [{ t: 'p', ps: {}, runs: [{ t: 'text', text: '&copy; # not', s: {} }] }]
    expect(docxToMarkdown(blocks)).toBe('\\&copy; # not\n')
  })
})

/** the file as the app saves it after `change` to its blocks, where something of the file can be kept */
async function resaved(src: string, change: (blocks: Block[]) => void, name = 'a.md') {
  const blocks = await blocksOf(src, name)
  change(blocks)
  return name === 'a.md' ? saveMarkdown(src, blocks).text : saveHtml(src, blocks)
}
const textIn = (b: Block) => (b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : '')).join('') : '')
/** the paragraph reading `text` (after its task box, when it has one) */
const indexOfText = (blocks: Block[], text: string) => blocks.findIndex((b) => textIn(b).replace(/^[☐☑]\s*/, '') === text)
/** `more` typed at the end of each paragraph reading one of `texts` */
const typedAt =
  (...texts: string[]) =>
  (blocks: Block[]) => {
    for (const i of texts.map((t) => indexOfText(blocks, t))) {
      const p = blocks[i] as Paragraph
      const run = p.runs[p.runs.length - 1] as { t: 'text'; text: string; s: object }
      blocks[i] = { ...p, runs: [...p.runs.slice(0, -1), { ...run, text: run.text + 'X' }] }
    }
  }
/** a new paragraph like the one reading `after`, put after it */
const newAfter = (blocks: Block[], after: string, text: string) => {
  const i = indexOfText(blocks, after)
  blocks.splice(i + 1, 0, { ...(blocks[i] as Paragraph), pid: undefined, runs: [{ t: 'text', text, s: {} }] })
}

describe('a list of which only the text of items was edited', () => {
  test('keeps every other line, and each edited item its own marker and number', async () => {
    for (const [src, texts, want] of [
      ['1. a\n2. b\n3. c\n', ['b'], '1. a\n2. bX\n3. c\n'],
      ['5) a\n6) b\n7) c\n', ['a', 'c'], '5) aX\n6) b\n7) cX\n'],
      ['* a\n*  b\n   + c\n', ['b'], '* a\n*  bX\n   + c\n'],
      ['+ [ ] a\n+ [x] b\n\n+ c', ['b'], '+ [ ] a\n+ [x] bX\n\n+ c'],
      ['- a\r\n- b\n  goes on\n- c\r\n', ['c'], '- a\r\n- b\n  goes on\n- cX\r\n'],
      ['- a\r\n- b\n- c\r\n', ['b'], '- a\r\n- bX\n- c\r\n'],
      ['intro\n\n3. a\n3. b\n\nend\n', ['a', 'end'], 'intro\n\n3. aX\n3. b\n\nendX\n'],
    ] as const) {
      expect(await resaved(src, typedAt(...texts))).toBe(want)
    }
  })

  /** the numbers of a list as the editor counts them again after a paragraph is added, moved or taken out */
  const renumber = (blocks: Block[]) => {
    let n = 0
    blocks.forEach((b, i) => {
      if (b.t !== 'p' || !b.marker?.num) return void (b.t === 'p' && !b.ps.indL && (n = 0))
      blocks[i] = { ...b, marker: { ...b.marker, num: { ...b.marker.num, n: ++n } } }
    })
  }

  // lines no one touched stay as the file has them: "2." stays "2.", where main rewrote the list with its first number
  test('any other edit of a list keeps the lines it did not touch', async () => {
    const L = '1. alpha\n2. bravo\n3. charlie\n'
    const cases: [string, (blocks: Block[]) => void, string][] = [
      // added, taken out, moved
      [L, (b) => (typedAt('alpha')(b), newAfter(b, 'charlie', 'delta')), '1. alphaX\n2. bravo\n3. charlie\n4. delta\n'],
      [L, (b) => (typedAt('alpha')(b), void b.splice(indexOfText(b, 'bravo'), 1)), '1. alphaX\n3. charlie\n'],
      [L, (b) => void b.push(...b.splice(0, 1)), '1. bravo\n2. charlie\n3. alpha\n'],
      // turned into text, split, joined
      [L, (b) => (typedAt('alpha')(b), void (b[1] = { ...(b[1] as Paragraph), marker: undefined, lst: undefined, ps: {} })), '1. alphaX\n\nbravo\n\n1. charlie\n'],
      [L, (b) => (newAfter(b, 'bravo', 'vo'), void ((b[1] as Paragraph).runs = [{ t: 'text', text: 'bra', s: {} }])), '1. alpha\n2. bra\n3. vo\n3. charlie\n'],
      [L, (b) => (void b.splice(1, 1), void ((b[0] as Paragraph).runs = [{ t: 'text', text: 'alphabravo', s: {} }])), '1. alphabravo\n3. charlie\n'],
      // an item of two lines
      [L, (b) => void ((b[1] as Paragraph).runs = [{ t: 'text', text: 'bravo\n# x', s: {} }]), '1. alpha\n2. bravo\\\n   \\# x\n3. charlie\n'],
      // a level given (with another item edited)
      [L, (b) => (typedAt('alpha')(b), void (b[1] = { ...(b[1] as Paragraph), ilvl: 1, marker: { ...(b[1] as Paragraph).marker!, num: undefined } })), '1. alphaX\n   1. bravo\n3. charlie\n'],
    ]
    for (const [src, change, want] of cases) {
      // (in CommonMark only the first number of a list counts: "1." then "3." shows 1 and 2)
      expect(await resaved(src, (blocks) => (change(blocks), renumber(blocks)))).toBe(want)
    }
  })

  test('a chunk with more than items and their lines keeps what was not touched', async () => {
    for (const [src, text, want] of [
      // a paragraph beside the list (a lazy line of its last item, to CommonMark), a quote, a table, an item without text
      ['1. alpha\n2. bravo\ntail\n', 'alpha', '1. alphaX\n2. bravo\ntail\n'],
      ['- a b\n> c d\n', 'c d', '- a b\n> c dX\n'],
      ['> c\n2. a\n3. b\n', 'c', '> cX\n2. a\n3. b\n'],
      ['1. alpha\n2. bravo\n| t |\n| --- |\n', 'alpha', '1. alphaX\n2. bravo\n| t |\n| --- |\n'],
      ['1. alpha\n2.\n3. charlie\n', 'alpha', '1. alphaX\n2.\n3. charlie\n'],
    ]) {
      expect(await resaved(src, typedAt(text))).toBe(want)
    }
    // (an item new after a list, with a quote further on: it is not written into the quote)
    const out = await resaved('- a\n- b\n\n> aa\n>\n> bb\n', (b) => (typedAt('b', 'aa')(b), newAfter(b, 'bX', 'c')))
    expect(out).toBe('- a\n- bX\n- c\n\n> aaX\n>\n> bb\n')
  })

  test('saved twice, and with an edit undone', async () => {
    const once = (await resaved('1. a\n2. b\n', typedAt('a')))!
    expect(await resaved(once, typedAt('b'))).toBe('1. aX\n2. bX\n')
    expect(await resaved('1. a\n2. b\n', () => {})).toBe('1. a\n2. b\n')
  })

  test('saving takes time in proportion to the items of a list', async () => {
    const time = async (n: number) => {
      const src = Array.from({ length: n }, (_, i) => `- item ${i}\n`).join('')
      const blocks = await blocksOf(src, 'a.md')
      typeInto(blocks, `item ${n >> 1}`)
      let best = Infinity
      for (let k = 0; k < 3; k++) {
        const t = performance.now()
        saveMarkdown(src, blocks).text
        best = Math.min(best, performance.now() - t)
      }
      return best
    }
    await time(1000)
    // (4 times the items: 16 times the time were each looked for among all)
    expect(await time(16000)).toBeLessThan(10 * (await time(4000)) + 100)
  })
})

describe('a file of many quotes, one of them edited', () => {
  test('is saved in time in proportion to the quotes', async () => {
    const time = async (n: number) => {
      const src = Array.from({ length: n }, (_, i) => `> quote ${i}\n\npara ${i}\n\n`).join('')
      const blocks = await blocksOf(src, 'a.md')
      typeInto(blocks, `quote ${n >> 1}`)
      let best = Infinity
      for (let k = 0; k < 3; k++) {
        const t = performance.now()
        saveMarkdown(src, blocks).text
        best = Math.min(best, performance.now() - t)
      }
      return best
    }
    await time(500)
    // (4 times the quotes: 16 times the time were the text written so far read again for each)
    expect(await time(8000)).toBeLessThan(10 * (await time(2000)) + 100)
  }, 30000)
})

describe('a heading of a Markdown file', () => {
  test('saves a look given to or taken from a word of it, at every level', async () => {
    for (let level = 1; level <= 6; level++) {
      const h = '#'.repeat(level)
      const look = (s: object) => (blocks: Block[]) => {
        const p = blocks[0] as Paragraph
        const run = p.runs[0] as { t: 'text'; text: string; s: object }
        p.runs = [{ ...run, text: 'Read the ' }, { ...run, text: 'manual', s: { ...run.s, ...s } }]
      }
      expect(await resaved(`${h} Read the manual\n\nrest\n`, look({ strike: true }))).toBe(`${h} Read the ~~manual~~\n\nrest\n`)
    }
  })

  test('keeps its line, marks and all, when a word is given a look Markdown cannot write there', async () => {
    for (let level = 1; level <= 6; level++) {
      const src = `${'#'.repeat(level)} **a** and *b*\n\nrest\n`
      for (const look of [{ u: 'single' }, { hl: 'yellow' }, { color: 'FF0000' }, { va: 'super' }])
        // (two runs: a heading is bold already, so "**a**" is no run of its own in the document)
        for (const at of [0, 1])
          expect(
            await resaved(src, (blocks) => {
              const r = (blocks[0] as Paragraph).runs[at] as { s: object }
              Object.assign(r, { s: { ...r.s, ...look } })
            }),
          ).toBe(src)
    }
  })

  test('of an HTML file is saved as before, whatever look part of it has', async () => {
    const src = '<h5 class="c" id="s"><span style="font-style:normal">Section five</span></h5>\n<p>edit here</p>\n'
    expect(await resaved(src, () => {}, 'a.html')).toBe(src)
    expect(await resaved(src, typedAt('edit here'), 'a.html')).toStartWith('<h5 class="c" id="s"><span style="font-style:normal">Section five</span></h5>\n')
  })
})

describe('an edited block quote loses no line', () => {
  test('a new paragraph after an edited line, and two lines edited together', async () => {
    // the new paragraph is a copy of the quoted one, so it is quoted: another paragraph of the same quote
    expect(await resaved('> aa\n\nend\n', (b) => (typedAt('aa')(b), newAfter(b, 'aaX', 'new')))).toBe('> aaX\n>\n> new\n\nend\n')
    expect(await resaved('> aa\n>\n> bb\n', (b) => (typedAt('aa')(b), newAfter(b, 'aaX', 'new')))).toBe('> aaX\n>\n> new\n>\n> bb\n')
    expect(await resaved('> aa\n>\n> bb\n', typedAt('aa', 'bb'))).toBe('> aaX\n>\n> bbX\n')
    expect(await resaved('> aa\r\n>\r\n> bb\r\n>\r\n> cc\r\n\r\nend\r\n', typedAt('aa', 'bb', 'cc'))).toBe('> aaX\r\n>\r\n> bbX\r\n>\r\n> ccX\r\n\r\nend\r\n')
  })
})
