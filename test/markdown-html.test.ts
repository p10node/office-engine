/**
 * HTML in a Markdown file (#173): what the page shows of it, that a save keeps what was not edited byte for byte, that
 * random files and edits come back as the same document, and that a hostile file costs what its size does and does
 * nothing. `MD_SEEDS=5000` for a longer hunt.
 */
import { describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { saveHtml, saveMarkdownFile, unlooked } from '../src/core/htmlcheck'
import { key, nothing, unitsOfSource } from '../src/core/markdown/held'
import { saveMarkdown, type Loss } from '../src/core/markdown/save'
import { markdownParas } from '../src/core/plain'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { docxBodyHtml, pictureData } from '../src/react/file/text'
import { load } from './docx-table-harness'

async function open(md: string) {
  const d = await load(new File([md], 'a.md'))
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  return d
}
const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

type D = Awaited<ReturnType<typeof open>>

/** every paragraph with its path, in the cells of tables too */
const all = (d: D): [string, any][] =>
  d.st.blocks.flatMap((b: any, i: number): [string, any][] =>
    b.t === 'p' ? [[String(i), b]] : b.t === 'tbl' ? b.rows.flatMap((r: any, y: number) => r.cells.flatMap((c: any, x: number) => c.blocks.map((p: any, k: number) => [`${i}.${y}.${x}.${k}`, p]))) : [],
  )
const tx = (p: any) => runsText(p.runs as RRun[])
const sel = (d: D, pa: string, a: number, f = pa, b = a): Sel => {
  const s = { a: { pa, o: a }, f: { pa: f, o: b } }
  d.ed.input.lastSel = s
  return s
}
/** the place `n` characters into the first `word` of the page */
function place(d: D, word: string, n = 0): [string, number] {
  const found = all(d).find(([, p]) => tx(p).includes(word))
  if (!found) throw new Error(`no ${word} in: ${all(d).map(([, p]) => tx(p)).join(' / ')}`)
  return [found[0], tx(found[1]).indexOf(word) + n]
}
/** as the app saves it: the file is opened again, before and after */
async function save(md: string, d: D) {
  await d.settle()
  const reopen = (text: string) => d.client.call('text.reread', text, 'a.md') as Promise<Block[]>
  const { text, lost } = await saveMarkdownFile(md, d.st.blocks, (t) => docxBodyHtml([t], new Map(), 'file'), await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>), await reopen(md), reopen)
  return { text, lost: lost.map((l) => l.what) }
}
/** the file opened, edited and saved; undone, it is the file again */
async function edited(md: string, edit: (d: D) => void | Promise<void>) {
  const d = await open(md)
  try {
    expect(await save(md, d)).toEqual({ text: md, lost: [] })
    await edit(d)
    const out = await save(md, d)
    for (let i = 0; i < 5; i++) {
      d.ed.undo()
      await d.settle()
    }
    expect((await save(md, d)).text).toBe(md)
    return out
  } finally {
    d.close()
  }
}

// ---------------------------------------------------------------- what is shown

/** the paragraphs of a file as words: `*bold*`, `_italic_`, `~struck~`, `+underlined+`, `=marked=`, `{small}`, `«code»`, `^raised^`, `,lowered,`, `[link](address)`, `▣` a picture, `↵` a line break */
function shown(md: string): string {
  type P = ReturnType<typeof markdownParas>[number]
  const run = (r: P['runs'][number]) => {
    const s = r.set ?? {}
    let t = r.text.replace(/\n/g, '↵')
    if (r.away) t = `▣${r.away.alt ?? ''}`
    else if (r.picture) t = `▣${r.picture.alt ?? ''}`
    if (s.va) t = s.va === 'sup' ? `^${t}^` : `,${t},`
    if (s.font) t = `«${t}»`
    if (s.sz) t = `{${t}}`
    if (s.hl) t = `=${t}=`
    if (s.u && !r.href) t = `+${t}+`
    if (s.strike) t = `~${t}~`
    if (s.i) t = `_${t}_`
    if (s.b) t = `*${t}*`
    return r.href ? `[${t}](${r.href})` : t
  }
  // (runs of one look are one stretch of text, however many elements of the file they are from)
  const text = (runs: P['runs']) => {
    const joined: P['runs'] = []
    for (const r of runs) {
      const last = joined.at(-1)
      if (last && !r.away && !r.picture && !last.away && !last.picture && last.href === r.href && JSON.stringify(last.set ?? {}) === JSON.stringify(r.set ?? {})) joined[joined.length - 1] = { ...last, text: last.text + r.text }
      else joined.push(r)
    }
    return joined.map(run).join('')
  }
  return markdownParas(md)
    .map((p) => {
      if (p.table) return `table ${p.table.rows.map((r) => r.map((c) => (c.paras[0].align === 'right' ? '→' : '') + c.paras.map((q) => text(q.runs)).join('¶')).join('|')).join(' / ')}`
      const kind = p.rule ? 'rule' : p.code !== undefined ? 'code' : p.heading ? `h${p.heading}` : p.list ? `${p.list === 'number' ? '1.' : '•'}${p.level ?? 0}${p.start ? `@${p.start}` : ''}` : ''
      return `${p.quote ? '> ' : ''}${p.align && p.align !== 'left' ? `(${p.align}) ` : ''}${kind ? `${kind} ` : ''}${text(p.runs)}`
    })
    .join('\n')
}

/** source, and what the page shows */
const INLINE: [string, string][] = [
  ['a<br>b a<br/>c a<BR />d', 'a↵b a↵c a↵d'],
  ['| x<br>y | z |\n|---|---|\n| 1 | 2<br>3 |', 'table *x↵y*|*z* / 1|2↵3'],
  ['# H<br>two', 'h1 H↵two'],
  // nothing of these is shown
  ['a <!-- note --> b', 'a  b'],
  ['a<!---->b', 'ab'],
  ['a<!-->b', 'ab'],
  ['a <?php x ?> b', 'a  b'],
  ['a <!DOCTYPE x> b', 'a  b'],
  ['a <![CDATA[x]]> b', 'a  b'],
  // looks
  // (a space between two of one look has it too, as between `**a** **b**`)
  ['<b>b</b> <strong>s</strong>, <i>i</i> <em>e</em>', '*b s*, _i e_'],
  ['<u>u</u> <ins>n</ins>, <s>s</s> <strike>k</strike> <del>d</del>', '+u+ +n+, ~s k d~'],
  ['<code>c</code> <kbd>k</kbd> <samp>s</samp> <tt>t</tt>', '«c k s t»'],
  ['<mark>m</mark> <small>s</small> x<sup>2</sup> H<SUB>2</SUB>O <sup id="1">i</sup>', '=m= {s} x^2^ H,2,O ^i^'],
  ['<b><i>both</i></b> x <b>bo <i>cross</b> it</i>', '*_both_* x *bo **_cross_*_ it_'],
  ['**<span>x</span>** a <span style="color:red">*em*</span>', '*x* a _em_'],
  // links and pictures: by the address rule of Markdown's
  ['<a href="https://e.org">l</a> <a href="#x">h</a>', '[l](https://e.org) [h](#x)'],
  ['<a href="javascript:alert(1)">a</a> <a href="JaVaScRiPt:x">b</a> <a href="&#106;avascript:x">c</a> <a href="data:text/html,x">d</a> <a href="vbscript:x">e</a>', 'a b c d e'],
  ['<a href="x" onclick="alert(1)">e</a>', '[e](x)'],
  ['p <img src="a.png" alt="A" width="100" height="50"> q', 'p ▣A q'],
  ['p <img src="https://e.org/a.png" alt="W"> q', 'p [▣W](https://e.org/a.png) q'],
  ['p <img> q', 'p  q'],
  // an element with no meaning here: its text is shown
  ['a <font color="red">f</font> <foo>bar</foo> <a name="top"></a>b<wbr>c <input type="checkbox">', 'a f bar bc'],
  ['a <script>alert(1)</script><style>p{}</style><iframe src="x"></iframe><textarea>*t*</textarea> b', 'a  b'],
  // no other end, or no HTML by CommonMark: as typed
  ['x <b>open', 'x <b>open'],
  ['x </b> close', 'x </b> close'],
  ['x<hr>y', 'x<hr>y'],
  ['a < b > c a <33> b', 'a < b > c a <33> b'],
  ['a <a h*ref="x"> b', 'a <a h*ref="x"> b'],
  ['x <a href="hi\'> y', 'x <a href="hi\'> y'],
  ['a <a href=\'bar\'title=title> b', 'a <a href=\'bar\'title=title> b'],
  ['`<br>` \\<br> x', '«<br>» <br> x'],
  ['foo <![CDATA[>&<]]> bar <!-- this is a --\ncomment - with hyphen -->', 'foo  bar'],
  ['a <foo /><bar\ndata="x >" boolean _b:c.d />b', 'a <foo /><bar data="x >" boolean _b:c.d />b'],
]

const BLOCKS: [string, string][] = [
  ['<!-- only -->\n\ntext', 'text'],
  ['<!--\nmany\nlines\n-->\n\ntext', 'text'],
  ['<!-- a --> after on the line', 'after on the line'],
  ['<div align="center">\n  <b>N</b> of it\n</div>', '(center) *N* of it'],
  ['<p align="right">r</p>\n\n<div style="text-align: center">c</div>\n\n<center>d</center>', '(right) r\n(center) c\n(center) d'],
  ['<h1 align="center">Title</h1>\n\n<p>one</p>\n<p><em>two</em></p>', '(center) h1 Title\none\n_two_'],
  ['<ul>\n<li>one</li>\n<li>two<ul><li>sub</li></ul></li>\n</ul>\n\n<ol start="3"><li>c</li></ol>', '•0 one\n•0 two\n•1 sub\n1.0@3 c'],
  ['<table>\n<tr><th>h</th></tr>\n<tr><td align="right">c<br>d</td></tr>\n</table>', 'table h / →c↵d'],
  ['<details>\n<summary>S</summary>\n\n**md** here\n\n- i\n\n</details>', 'S\n*md* here\n•0 i'],
  ['<div>\n**not md**\n</div>', '**not md**'],
  ['<div>\n\n**md**\n\n</div>', '*md*'],
  ['<div>\n  <p>deep <span>sp</span></p>\n</div>\n*after*', 'deep sp\n*after*'],
  ['> <div>\n> in quote\n> </div>', '> in quote'],
  ['<hr>', 'rule '],
  ['<div>\n<p>x</p>\n<hr size="2"/>\n<p>y</p>\n</div>', 'x\nrule \ny'],
  ['<p>x<hr>y</p>', 'x\nrule \ny'],
  ['para\n<div>interrupts</div>', 'para\ninterrupts'],
  ['para\n<custom>stays in it</custom>', 'para stays in it'],
  ['    <div>code</div>', 'code <div>code</div>'],
  ['```\n<br>\n```', 'code <br>'],
  // nothing of these does anything or is shown
  ['<script>\nalert(1)\n</script>\n\n<style>\np{}\n</style>\n\n<iframe src="https://e.org"></iframe>\n\n<textarea>\nt\n</textarea>\n\nend', 'end'],
  ['<form action="x">\n<input value="v">\n<button>go</button>\n</form>\n\nend', 'end'],
  ['<div onclick="x()">d<script>s</script></div>', 'd'],
  ['<img src="x.png" onerror="alert(1)" alt="I">', '▣I'],
  ['<a href="javascript:alert(1)">\n<img src="x.png" alt="I">\n</a>', '▣I'],
  ['<div><a href="javascript:x">j</a> <a href="https://ok.example">ok</a></div>', 'j [ok](https://ok.example)'],
  ['</div>\n\n<?pi\n?>\n\n<![CDATA[\nx\n]]>\n\n<!DOCTYPE html>\n\nend', 'end'],
]

describe('what a Markdown file with HTML shows', () => {
  for (const [md, want] of [...INLINE, ...BLOCKS]) test(JSON.stringify(md), () => expect(shown(md)).toBe(want))

  test('and saved unedited, each is its bytes', async () => {
    for (const [md] of [...INLINE, ...BLOCKS])
      for (const file of [`${md}\n`, `before\n\n${md}\n\nafter\n`, `${md}\r\n`]) {
        const d = await open(file)
        expect([file, await save(file, d)]).toEqual([file, { text: file, lost: [] }])
        d.close()
      }
  }, 60_000)
})

// ---------------------------------------------------------------- saving

/** a file, and a word of its page that is written in it as it is shown */
const ROWS: [string, string][] = [
  ['alpha<br>omega\n', 'alpha'],
  ['alpha<br>omega\n', 'omega'],
  ['one <!-- a note --> two\n', 'one'],
  ['one <!-- a note --> two\n', 'two'],
  ['a <u>under</u> end\n', 'under'],
  ['a <kbd>Ctrl</kbd> end\n', 'Ctrl'],
  ['a <span class="x">spanned</span> end\n', 'spanned'],
  ['a <mark>marked</mark> end\n', 'marked'],
  ['see <a href="http://e.com" target="_blank">here</a> now\n', 'here'],
  ['an <img src="http://e.com/a.png" alt="pic" width="20"> now\n', 'now'],
  ['| a | b |\n|---|---|\n| xx<br>yy | zz <!-- c --> |\n', 'yy'],
  ['| a | b |\n|---|---|\n| xx<br>yy | zz <!-- c --> |\n', 'zz'],
  ['<p align="center">\n  <img src="logo.png" width="100" alt="Logo">\n  <br>\n  <b>Name</b> of it\n</p>\n\ntext\n', 'it'],
  ['<details>\n<summary>More</summary>\n\nSome **bold** text\n\n</details>\n', 'More'],
  ['<div>\nalpha <!-- n --> omega\n</div>\n', 'omega'],
  ['# a <a name="x"></a>title<br>two\n', 'title'],
  ['> <div align="right">\n> right words\n> </div>\n', 'words'],
  ['- <div>\n  item words\n  </div>\n- next\n', 'words'],
  ['<!-- head -->\n<div class="k" data-x="1">\n    <p   id="p">spaced    out words</p>\n</div>\n<!-- foot -->\n\nend\n', 'words'],
  ['a <script>s()</script> then\n\n<script>\nrun()\n</script>\n\nend\n', 'then'],
]

describe('a save after an edit beside HTML', () => {
  for (const [md, word] of ROWS)
    test(`typing in ${JSON.stringify(word)} of ${JSON.stringify(md)}`, async () => {
      for (const n of [0, 1, word.length]) {
        const out = await edited(md, (d) => {
          const [pa, o] = place(d, word, n)
          opInsert(d.ed, sel(d, pa, o), 'Q')
        })
        let i = md.lastIndexOf(word) + n
        // (a link takes nothing typed at its end)
        if (n === word.length && md.startsWith('</a>', i)) i += 4
        // (typed before an empty anchor's word, it stands before the anchor)
        if (!n && md.slice(0, i).endsWith('<a name="x"></a>')) i -= '<a name="x"></a>'.length
        // (typed where an element begins, it has the look of what is before: outside)
        if (!n && md[i - 1] === '>' && /<(u|kbd|span|mark|a)\b[^<>]*>$/.test(md.slice(0, i))) i = md.lastIndexOf('<', i - 1)
        expect(out).toEqual({ text: `${md.slice(0, i)}Q${md.slice(i)}`, lost: [] })
      }
    })

  const del = (from: string, n: number, to: string, m: number) => (d: D) => {
    const [a, b] = [place(d, from, n), place(d, to, m)]
    opDelete(d.ed, sel(d, a[0], a[1], b[0], b[1]))
  }
  const enter = (word: string, n: number) => (d: D) => {
    const [pa, o] = place(d, word, n)
    opEnter(d.ed, sel(d, pa, o))
  }
  const join = (word: string) => (d: D) => opBackspace(d.ed, sel(d, place(d, word)[0], 0))
  /** what was done, the file, the edit, the file saved, and whether a loss is said */
  const EDITS: [string, string, (d: D) => void, string, Loss[]?][] = [
    ['deleted up to a comment: it stays', 'alpha omega <!-- c --> end\n', del('alpha', 2, 'omega', 3), 'alga <!-- c --> end\n'],
    ['deleted across a comment: all of it goes, and it is said', 'one <!-- a note --> two\n', del('one', 2, 'two', 1), 'onwo\n', ['html']],
    ['the words before a comment deleted: it does not begin the line, which would be a block of HTML', 'w1 <!-- c --> w3\n', del('w1', 0, 'w3', 0), 'w3<!-- c -->\n'],
    ['deleted across a paragraph that holds one', 'x\n\nalpha <!-- c --> beta\n\ny\n', del('x', 0, 'y', 1), '', ['html']],
    ['deleted across a <br>', 'alpha<br>beta\n', del('alpha', 3, 'beta', 2), 'alpta\n'],
    ['deleted across the end of an element', 'a <u>under</u> end\n', del('under', 2, 'end', 1), 'a <u>un</u>nd\n'],
    ['deleted in an element', 'a <span class="x">span words</span> end\n', del('span', 2, 'words', 2), 'a <span class="x">sprds</span> end\n'],
    ['split behind a comment', 'alpha <!-- c --> <u>beta</u> gamma\n', enter('gamma', 0), 'alpha <!-- c --> <u>beta</u>\n\ngamma\n'],
    ['split in an element', 'a <kbd>Ctrl</kbd> end\n', enter('Ctrl', 2), 'a <kbd>Ct</kbd>\n\n<kbd>rl</kbd> end\n'],
    ['split behind a <br>', 'alpha<br>beta\n', enter('beta', 2), 'alpha<br>be\n\nta\n'],
    ['split in a centred block', '<p align="center">\n  centered words\n</p>\n', enter('words', 0), '<p align="center">\n  centered </p>\n<p align="center">words\n</p>\n'],
    ['joined, comments in both', 'one <!-- a note -->\n\n<u>two</u> <!-- b -->\n', join('two'), 'one<!-- a note --><u>two<!-- b --></u>\n'],
    ['joined in a block', '<div>\n<p>first</p>\n<p>second</p>\n</div>\n', join('second'), '<div>\n<p>firstsecond</p>\n</div>\n'],
    ['a block joined to the paragraph before it', 'alpha\n\n<div>\nbeta\n</div>\n', join('beta'), 'alphabeta\n'],
    ['a paragraph joined to a block', '<div>\nbeta\n</div>\n\nalpha\n', join('alpha'), '<div>\nbetaalpha\n</div>\n'],
    ['one line of a block changed, the others untouched', '<div>\n  <b>bold</b> words<br>\n  <span id="q">more</span> here\n</div>\n', del('here', 0, 'here', 2), '<div>\n  <b>bold</b> words<br>\n  <span id="q">more</span> re\n</div>\n'],
    // (the writer does not keep the break of the source in front of what is typed at a line's start)
    ['typed before the first element of a line of a block', '<p>\n  one<br>\n  <b>Name</b> of it\n</p>\n', (d) => {
      const [pa, o] = place(d, 'Name')
      opInsert(d.ed, sel(d, pa, o), 'Q')
    }, '<p>\n  one<br>Q<b>Name</b> of it\n</p>\n'],
  ]
  EDITS.push(
    ['typed beside a rule of HTML: the rule stays as written', '<div>\n<p>x</p>\n<hr size="2" class="k">\n<p>y</p>\n</div>\n', (d) => opInsert(d.ed, sel(d, ...place(d, 'y', 1)), 'Q'), '<div>\n<p>x</p>\n<hr size="2" class="k">\n<p>yQ</p>\n</div>\n'],
    ['the block that begins an element deleted whole: said', 'a\n\n<details>\n<summary>s</summary>\n\ntext\n\n</details>\n', del('a', 1, 's', 1), 'a\n\ntext\n\n</details>\n', ['html']],
    ['left aligned by hand inside a block that a centred element is around', '<div align="center">\n\n<p>one two</p>\n\n</div>\n', (d) => {
      sel(d, ...place(d, 'one'), ...place(d, 'one', 3))
      d.ed.setPara({ align: 'left' }, { align: 'left' })
    }, '<div align="center">\n\n<p>one two</p>\n\n</div>\n', ['format']],
    ['a rule of HTML deleted', 'a\n\n<hr>\n\nb\n', (d) => opDelete(d.ed, sel(d, '0', 1, '1', 0)), 'a\n\nb\n'],
  )
  for (const [what, md, edit, text, lost = []] of EDITS) test(what, async () => expect(await edited(md, edit)).toEqual({ text, lost }))

  test('typed in a cell of a table of HTML: the cell alone is written anew, as the app writes it', async () => {
    const md = '<table>\n  <tr><th>h</th><th>k</th></tr>\n  <tr><td align="right">c<br>d</td>\n      <td><b>e</b></td></tr>\n</table>\n'
    const d = await open(md)
    opInsert(d.ed, sel(d, ...place(d, 'e', 1)), 'Q')
    await d.settle()
    const images = await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>)
    expect(saveMarkdown(md, d.st.blocks, images, (t) => docxBodyHtml([t], images, 'file'))).toMatchObject({ text: md.replace('<b>e</b>', '<b>eQ</b>'), lost: [] })
    d.close()
  })

  // (a picture the document holds says no mark, as its tag or an element around it would)
  test('a picture in an `<img>` of a `data:` address keeps its tag and its width through an edit', async () => {
    const img = `<img src="${PNG}" width="10">`
    for (const md of [`p ${img} q\n\nend\n`, `| a | b |\n|---|---|\n| ${img} | c |\n\nend\n`, `<b>b ${img}</b> <a href="http://e.com">${img}</a>\n\nend\n`, `![x](${PNG}) <!-- c -->\n\nend\n`, `a <!-- c --> ${img} <!-- d --> q\n\nend\n`])
      expect(await edited(md, (d) => opInsert(d.ed, sel(d, ...place(d, 'end', 0)), 'Q'))).toEqual({ text: md.replace(/end\n$/, 'Qend\n'), lost: [] })
    const md = `p ${img} q\n`
    expect(await edited(md, (d) => opInsert(d.ed, sel(d, '0', 0), 'Q'))).toEqual({ text: `Q${md}`, lost: [] })
  })

  test('aligned by an element around blocks of Markdown, as GitHub aligns them, and a save owes nothing for it', async () => {
    const head = '<div align="center">\n\n# Title\n\ntext **md**\n\n- item\n\n| a | b |\n|---|--:|\n| c | d |\n\n<p>para</p>\n\n</div>\n\nafter\n'
    expect(shown(head)).toBe('(center) h1 Title\n(center) text *md*\n(center) •0 item\ntable *a*|→*b* / c|→d\n(center) para\nafter')
    expect(markdownParas(head)[3].table!.rows.map((r) => r.map((c) => c.paras[0].align))).toEqual([['center', 'right'], ['center', 'right']])
    // the innermost says it; a `<p>` around does not; one with no end reaches to the end of its container
    expect(shown('<center>\n\n> <div align="right">\n>\n> q\n\nr\n')).toBe('> (right) q\n(center) r')
    expect(shown('<div style="text-align: right">\n<div>\n\nx\n\n</div>\n\ny\n\n</div>\n\nz\n')).toBe('(right) x\n(right) y\nz')
    expect(shown('<p align="center">\n\nx\n\n</p>\n')).toBe('x')
    for (const [word, typed] of [['Title', '# TitleQ'], ['md', 'text **mdQ**'], ['item', '- itemQ'], ['c', '| cQ | d |'], ['para', '<p>paraQ</p>'], ['after', 'afterQ']]) {
      const out = await edited(head, (d) => opInsert(d.ed, sel(d, ...place(d, word, word.length)), 'Q'))
      expect([word, out.lost, out.text.split('\n').includes(typed), out.text.split('\n').length]).toEqual([word, [], true, head.split('\n').length])
    }
    // Enter: what is made there is written inside the element
    const made = await edited(head, (d) => {
      const [pa, o] = place(d, 'md', 2)
      opEnter(d.ed, sel(d, pa, o))
      opInsert(d.ed, sel(d, String(Number(pa) + 1), 0), 'N')
    })
    expect(made).toEqual({ text: head.replace('text **md**\n', 'text **md**\n\n**N**\n'), lost: [] })
    // aligned otherwise by hand, or moved: told
    for (const [word, align] of [['md', 'left'], ['after', 'center']] as const) {
      const out = await edited(head, (d) => {
        sel(d, ...place(d, word), ...place(d, word, word.length))
        d.ed.setPara({ align }, { align })
      })
      expect([word, out]).toEqual([word, { text: head, lost: ['format'] }])
    }
  })

  // (which of two tags of one picture a rewritten paragraph had is not known: it is written as Markdown, and the app says so)
  test('two tags of one `data:` picture with two widths, their paragraph split: the widths are reported lost', async () => {
    const md = `p <img src="${PNG}" width="10"> q <img src="${PNG}" width="40">\n`
    const d = await open(md)
    opEnter(d.ed, sel(d, '0', 4))
    await d.settle()
    const images = await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>)
    const { text } = saveMarkdown(md, d.st.blocks, images)
    expect(text).toBe(`p ![](${PNG})\n\nq ![](${PNG})\n`)
    expect(unlooked(d.st.blocks, (await d.client.call('text.reread', text, 'a.md')) as Block[]).length).toBe(2)
    d.close()
  })

  // (the save compares the words and their italic, strike and links: the app's reading of the file it wrote, the rest)
  test('a look the writer of a block of HTML leaves out is found in the file opened again', async () => {
    for (const md of ['<div>\nalpha word beta\n</div>\n', '<h2>word head</h2>\n', '<table>\n<tr><th>word</th><td>y</td></tr>\n</table>\n']) {
      for (const [look, said] of [[{ caps: true }, 1], [{ b: false }, 0], [{ u: 'single' }, 0]] as const) {
        const d = await open(md)
        const [pa, o] = place(d, 'word')
        sel(d, pa, o, pa, o + 4)
        d.ed.format(look as object, look as object)
        await d.settle()
        const { text, lost, html } = saveMarkdown(md, d.st.blocks, new Map(), (t) => docxBodyHtml([t], new Map(), 'file'))
        const found = unlooked(d.st.blocks, (await d.client.call('text.reread', text, 'a.md')) as Block[], html)
        expect([md, look, lost, found.length]).toEqual([md, look, [], said])
        d.close()
      }
    }
  })

  test('a titled link pasted into a block of HTML: its title is not written there, and that is said', async () => {
    const source = await open('[site](http://a.test "T")\n')
    const all_ = new Map<string, string>()
    const clip = { files: [], setData: (t: string, x: string) => void all_.set(t, x), getData: (t: string) => all_.get(t) ?? '' } as unknown as DataTransfer
    expect(source.ed.copy(sel(source, '0', 0, '0', 4), clip, false)).toBe(true)
    source.close()
    const md = '<div>\nsome text\n</div>\n'
    const d = await open(md)
    d.ed.pasteRich(sel(d, '0', 4), clip)
    await Bun.sleep(5)
    expect(await save(md, d)).toEqual({ text: '<div>\nsome<a href="http://a.test">site</a> text\n</div>\n', lost: ['link'] })
    d.close()
  })
})

// ---------------------------------------------------------------- what an untouched file must keep

/** opened and saved as the app does it, with no edit: the same bytes, and nothing said */
async function untouched(files: string[]) {
  for (const md of files) {
    const d = await open(md)
    await d.settle()
    const { text, lost } = saveMarkdown(md, d.st.blocks, new Map(), (t) => docxBodyHtml([t], new Map(), 'file'))
    d.close()
    expect([md, text, lost]).toEqual([md, md, []])
  }
}

describe('saved with no edit, or with an edit elsewhere', () => {
  test('a block that says how it is aligned or indented, inside what aligns or indents it too', async () => {
    await untouched([
      '<div align="center">\n\n<h1 align="center">T</h1>\n\n</div>\n',
      '<div align="center">\n\n<p style="text-align:center">T</p>\n\n</div>\n',
      '<center>\n\n<table>\n<tr><td align="center">c</td></tr>\n</table>\n\n</center>\n',
      '<div align="right">\n\n<div align="right">\nT\n</div>\n\n</div>\n',
      '- <p style="margin-left:40px">a</p>\n',
      '- x\n\n  <p style="margin-left:40px">a</p>\n',
    ])
  })

  test('an element around nothing but space, pictures or breaks', async () => {
    await untouched(
      ['<b> </b>', '<u>\n</u>', '<b> <!--c--> </b>', '<b> <br> </b>', '<a href="u"> <br> </a>', '<b> <img src="a.png"> </b>', '<b><img src="a.png"></b>', '<a href="u"> </a>', '<kbd>&nbsp;</kbd>', '<kbd>x&nbsp;y</kbd>'].flatMap((el) => [`a ${el} b\n`, `${el} b\n`, `| h |\n|---|\n| ${el.replace(/\n/g, ' ')} |\n`]),
    )
  })

  test('a list item that begins with a block of HTML that shows nothing', async () => {
    const hidden = ['<!-- c -->', '<!--\nc\n-->', '<div>\n</div>', '</div>', '<div align="center">', '<details>', '<p></p>', '<script>\nx()\n</script>', '<!-- a -->\n<!-- b -->']
    await untouched(hidden.flatMap((h) => [`- ${h.replace(/\n/g, '\n  ')}\n- b\n\nend\n`, `- a\n- ${h.replace(/\n/g, '\n  ')}\n\n  text\n- b\n`, `1. ${h.replace(/\n/g, '\n   ')}\n\n   text\n2. two\n`]))
    for (const h of hidden) {
      const md = `- ${h.replace(/\n/g, '\n  ')}\n- b\n\nend\n`
      expect(await edited(md, (d) => opInsert(d.ed, sel(d, ...place(d, 'end', 3)), 'Q'))).toEqual({ text: md.replace(/end\n$/, 'endQ\n'), lost: [] })
    }
    // typed into the empty item: its comment is not written again, and that is said
    expect(await edited('- <!-- c -->\n- b\n', (d) => opInsert(d.ed, sel(d, '0', 0), 'X'))).toEqual({ text: '- X\n- b\n', lost: ['html'] })
  })

  test('elements with nothing to show, one in another: none of their tags is text', () => {
    for (const el of ['<span><span></span></span>', '<a name="x"><b></b></a>', '<span><span></span><!--c--></span>']) expect([el, shown(`a ${el} b`)]).toEqual([el, 'a  b'])
  })

  test('an `<img>` whose address or alt text the document writes otherwise', async () => {
    const md = '[m](javascript:x) <img src="data:image/svg+xml,<svg>" alt="i">\n\nend\n'
    expect(await edited(md, (d) => opInsert(d.ed, sel(d, ...place(d, 'end', 3)), 'Q'))).toEqual({ text: md.replace(/end\n$/, 'endQ\n'), lost: [] })
  })
})

/** as the app saves: with the document the file opens as */
async function saveInApp(md: string, d: D) {
  await d.settle()
  const images = await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>)
  const { text, lost } = saveMarkdown(md, d.st.blocks, images, (t) => docxBodyHtml([t], images, 'file'), await d.client.call('text.reread', md, 'a.md'))
  return { text, lost: lost.map((l) => l.what) }
}

describe('saved by the app, which knows the document the file opened as', () => {
  /** what a document says in other words than the file */
  const OTHERWISE = [
    '| a          | b   |\n| :--------- | :-- |\n| one&#xA;two  | x   |\n',
    '*   `fn` **any**&#x20;\n*   more\n',
    'a line that ends in&#x20;\n',
  ]

  test('what nobody edited is as the file has it, whatever is edited beside it', async () => {
    for (const part of OTHERWISE) {
      const md = `first words\n\n${part}\nlast words\n`
      const d = await open(md)
      expect(await saveInApp(md, d)).toEqual({ text: md, lost: [] })
      opInsert(d.ed, sel(d, ...place(d, 'words')), 'Q')
      expect(await saveInApp(md, d)).toEqual({ text: md.replace('words', 'Qwords'), lost: [] })
      d.close()
    }
  })

  test('what the document says otherwise than the file, and did when it was opened, is as the file has it', async () => {
    const md = 'first words\n\n*   its  own&#x20;spacing\n\nlast words\n'
    const d = await open(md)
    // (as if a reader and the document disagreed: another text there, before any edit)
    const other = (blocks: Block[]) => structuredClone(blocks).map((b) => (b.t === 'p' && b.lst ? { ...b, runs: b.runs.map((x) => (x.t === 'text' ? { ...x, text: 'no such words' } : x)) } : b))
    const [opened, now] = [other(d.st.blocks), other(d.st.blocks)]
    expect(saveMarkdown(md, now, new Map(), undefined, opened)).toMatchObject({ text: md, lost: [] })
    expect(saveMarkdown(md, now).text).toContain('no such words')
    d.close()
  })

  test('a block of HTML that nobody edited is its source, one that somebody did is changed there alone', async () => {
    const md = '<div>\n<a href="u"><div>inner</div>text</a><br>next\n</div>\n\n<ul>\n<li>one\n<li>two&nbsp;\n</ul>\n\nend\n'
    const d = await open(md)
    opInsert(d.ed, sel(d, ...place(d, 'two', 1)), 'Q')
    expect(await saveInApp(md, d)).toEqual({ text: md.replace('two', 'tQwo'), lost: [] })
    d.close()
  })
})

test('a line that begins in an element holding a block and goes on behind it is saved, in an HTML file too', async () => {
  const SOURCES = ['<a href="u"><div>i</div>x</a><br>y', '<div><a href="u"><div>i</div>x</a> y</div>', '<div>\n<br>\n<br>\n<a href="u">\n<div>i</div>\n<b>x</b>\n</a>y\n<br>\n</div>']
  for (const src of SOURCES) {
    const d = await load(new File([src], 'a.html'))
    const reopen = (text: string) => d.client.call('text.reread', text, 'a.html') as Promise<Block[]>
    expect([src, await saveHtml(src, d.st.blocks, () => '', new Map(), reopen)]).toEqual([src, { text: src, lost: [] }])
    d.ed.input.sel = () => d.ed.input.lastSel
    d.ed.input.readSel = () => null
    opInsert(d.ed, sel(d, ...place(d, 'y')), 'Q')
    await d.settle()
    expect([src, await saveHtml(src, d.st.blocks, () => '', new Map(), reopen)]).toEqual([src, { text: src.replace('y', 'Qy'), lost: [] }])
    d.close()
    const md = `${src}\n\nend\n`
    expect(await edited(md, (d) => opInsert(d.ed, sel(d, ...place(d, 'end')), 'Q'))).toEqual({ text: `${src}\n\nQend\n`, lost: [] })
  }
})

test('text deleted up to a rule, its paragraph too: the rule stays', async () => {
  const up = (from: string, to: number) => (d: D) => {
    const [pa, o] = place(d, from)
    opDelete(d.ed, sel(d, pa, o, String(to), 0))
  }
  for (const [md, change, want] of [
    ['<p>gone</p>\n\n---\n\nend\n', up('gone', 1), '---\n\nend\n'],
    ['<div>gone</div>\n\n<hr>\n\nend\n', up('gone', 1), '<hr>\n\nend\n'],
    ['gone\n\n<hr>\n\nend\n', up('gone', 1), '<hr>\n\nend\n'],
    ['<p>gone</p>\n<hr>\n<p>end</p>\n', up('gone', 1), '<hr>\n<p>end</p>\n'],
    ['<p>one</p>\n<p>gone</p>\n\n---\n\nend\n', up('gone', 2), '<p>one</p>\n\n---\n\nend\n'],
  ] as const)
    expect([md, await edited(md, change)]).toEqual([md, { text: want, lost: [] }])
})

test('typed at the edge of a link with elements in it: out of the link, and out of them', async () => {
  for (const [md, word, at, want] of [
    ['<a href="u"><div>i0</div>x</a> yy\n', 'i0', 0, 'Q<a href="u"><div>i0</div>x</a> yy\n'],
    ['<a href="u"><kbd>Name</kbd> more</a> text\n', 'Name', 0, '`Q`<a href="u"><kbd>Name</kbd> more</a> text\n'],
    ['<a href="u">more <b>Name</b></a> text\n', 'Name', 4, '<a href="u">more <b>Name</b></a>**Q** text\n'],
  ] as const)
    expect([md, await edited(md, (d) => opInsert(d.ed, sel(d, ...place(d, word, at)), 'Q'))]).toEqual([md, { text: want, lost: [] }])
  // (marked text has no form but the element's: it is there twice, and nothing is said to be lost)
  const md = '<a href="u"><mark>Name</mark> more</a> text\n'
  expect(await edited(md, (d) => opInsert(d.ed, sel(d, ...place(d, 'Name')), 'Q'))).toEqual({ text: '<mark>Q<a href="u">Name</a></mark><a href="u"> more</a> text\n', lost: [] })
})

test('another color on marked words is said to be lost, a comment that code shows too is not', async () => {
  const color = (hl: string) => (d: D) => {
    const [pa, o] = place(d, 'mm')
    const at = sel(d, pa, o, pa, o + 2)
    d.ed.input.readSel = () => at
    d.ed.format({ hl }, { hl })
  }
  expect(await edited('a <mark>mm</mark> b\n', color('yellow'))).toEqual({ text: 'a <mark>mm</mark> b\n', lost: [] })
  expect((await edited('a <mark>mm</mark> b\n', color('green'))).lost).toEqual(['format'])
  const md = '<div>\n<!-- x -->\nkeep\n</div>\n\n```\n<!-- x -->\n```\n\nend\n'
  const { text, lost } = await edited(md, (d) => opDelete(d.ed, sel(d, '1', 0, '1', 10)))
  expect([text.startsWith('<div>\n<!-- x -->\nkeep\n</div>\n'), text.split('<!--').length, lost]).toEqual([true, 2, []])
})

test('an element around a picture by reference, a footnote’s mark or a formula stays around it', async () => {
  const defs = '\n\n[1]: https://a.example\n[2]: https://a.example/b.svg\n[^n]: note\n'
  const typed = (...words: string[]) => (d: D) => {
    for (const w of words) opInsert(d.ed, sel(d, ...place(d, w)), 'Q')
  }
  for (const line of [
    '# name here <sup>[![badge][2]][1]</sup>', '# name here **[![badge][2]][1]**', 'name here <sup>![badge][2]</sup>', 'name here <kbd>[![badge][2]][1]</kbd>',
    'name here <sup>[^n]</sup>', 'name here <b>[^n]</b>', 'name here <kbd>[^n]</kbd>', 'name here <a href="u">[^n]</a>', 'name here <span title="t">$x$</span>', '![a][2] name here ![b][2]',
  ])
    expect([line, await edited(line + defs, typed('here'))]).toEqual([line, { text: line.replace('here', 'Qhere') + defs, lost: [] }])
  // (edited on both sides of it, the paragraph is written anew: one element still)
  const within = (d: D) => {
    for (const w of ['one', 'two', 'here']) opInsert(d.ed, sel(d, ...place(d, w, 1)), 'Q')
  }
  for (const line of ['a <kbd>one $x$ two</kbd> here <b>q</b>', 'a <kbd>one[^n] two</kbd> here', 'a <u>one $x$[^n] two</u> here'])
    expect([line, await edited(line + defs, within)]).toEqual([line, { text: line.replace(/one|two|here/g, (w) => `${w[0]}Q${w.slice(1)}`) + defs, lost: [] }])
})

test('an edit in a table whose rows are of unequal length, or in a heading of level 5, loses nothing and says nothing', async () => {
  const row = (...cells: string[]) => `<tr>${cells.map((c) => (c[0] === '<' ? c : `<td>${c}</td>`)).join('')}</tr>`
  for (const html of [
    `<table>\n${row('word', 'b', 'c')}\n${row('d')}\n</table>`,
    `<table>\n${row('a')}\n${row('word', 'c')}\n</table>`,
    `<table>\n${row('<td rowspan="2" colspan="2">a</td>', 'b')}\n${row('word')}\n${row('c')}\n</table>`,
    `<table>\n${row(`<td><table>${row('in')}</table></td>`, 'b')}\n${row('word')}\n</table>`,
    '<h5 align="center">a word</h5>', '<h6>a <em>slanted</em> word</h6>',
  ])
    expect(await edited(`${html}\n`, (d) => opInsert(d.ed, sel(d, ...place(d, 'word')), 'Q'))).toEqual({ text: `${html.replace('word', 'Qword')}\n`, lost: [] })
})

test('an anchor or a title that goes with its link is said to be lost', async () => {
  for (const attribute of ['id="top"', 'name="top"', 'title="Tip"']) {
    const md = `x <a ${attribute} href="u">link words</a> y\n`
    const d = await open(md)
    const [a, b] = [place(d, 'link'), place(d, 'words', 5)]
    await d.ed.setLink('https://n.example/', sel(d, a[0], a[1], b[0], b[1]))
    expect([attribute, await save(md, d)]).toEqual([attribute, { text: 'x [link words](https://n.example/) y\n', lost: ['html'] }])
    d.close()
  }
})

test('text behind a rule of HTML that Backspace takes away is not written as HTML', async () => {
  expect(await edited('a\n\n<hr>\n\nb\n', (d) => opBackspace(d.ed, sel(d, place(d, 'b')[0], 0)))).toEqual({ text: 'a\n\nb\n', lost: [] })
})

test('a block of HTML that begins with a comment, joined to the paragraph before it: the comment is said to be lost', async () => {
  for (const md of ['aaa\n\n<!-- c --> text\n\nlast\n', 'aaa\n\n<div>\n<!--\nc\n-->\ntext\n</div>\n'])
    expect((await edited(md, (d) => opBackspace(d.ed, sel(d, place(d, 'text')[0], 0)))).lost).toContain('html')
})

test('underlined text moved out of a block of HTML into a heading is said to lose its underline', async () => {
  const md = '# w3 w4\n\n<div>\n<b>w5</b> <u>w6</u> dd\n</div>\n'
  const out = await edited(md, (d) => {
    const [a, b] = [place(d, 'w4'), place(d, 'w6')]
    opDelete(d.ed, sel(d, a[0], a[1], b[0], b[1]))
  })
  expect(out).toEqual({ text: '# w3 w6 dd\n', lost: ['format'] })
})

test('a rule in a block of HTML: typed on, joined to what is beside it, deleted, made again with Enter', async () => {
  const md = '<p>w0</p>\n<hr>\n<p class="c">w1</p>\n'
  const last = '<p class="c">w1</p>\n'
  const type = (d: D, pa: string, text = 'Q') => opInsert(d.ed, sel(d, pa, 0), text)
  const cases: [string, ((d: D) => void)[], string][] = [
    ['typed on it', [(d) => type(d, '1')], `<p>w0</p>\n<p>Q</p>\n<hr>\n${last}`],
    ['Enter behind what was typed', [(d) => type(d, '1'), (d) => opEnter(d.ed, sel(d, '1', 1))], `<p>w0</p>\n<p>Q</p>\n<hr>\n${last}`],
    ['Enter on it', [(d) => opEnter(d.ed, sel(d, '1', 0))], `<p>w0</p>\n<hr>\n<hr>\n${last}`],
    ['the text before it deleted, up to it', [(d) => opDelete(d.ed, sel(d, '0', 0, '1', 0))], `<hr>\n${last}`],
    ['and typed there', [(d) => opDelete(d.ed, sel(d, '0', 0, '1', 0)), (d) => type(d, '0')], `<p>Q</p>\n<hr>\n${last}`],
    ['deleted, with some of the text behind it', [(d) => opDelete(d.ed, sel(d, '1', 0, '2', 1))], '<p>w0</p>\n<p class="c">1</p>\n'],
    ['Backspace on it', [(d) => opBackspace(d.ed, sel(d, '1', 0))], `<p>w0</p>\n${last}`],
    ['Backspace behind it', [(d) => opBackspace(d.ed, sel(d, '2', 0))], `<p>w0</p>\n${last}`],
    ['deleted up to an empty line behind it', [(d) => opEnter(d.ed, sel(d, '2', 0)), (d) => opDelete(d.ed, sel(d, '1', 0, '2', 0))], `<p>w0</p>\n<p class="c"><br></p>\n${last}`],
  ]
  const got: [string, unknown][] = []
  for (const [what, steps] of cases)
    got.push([what, await edited(md, async (d) => {
      for (const step of steps) {
        step(d)
        await d.settle()
      }
    })])
  expect(got).toEqual(cases.map(([what, , text]) => [what, { text, lost: [] }]))
})

test('a rule in a cell of a table of HTML, or alone among Markdown, goes the same way', async () => {
  const cell = (inside: string) => `<table>\n<tr><td>${inside}</td></tr>\n</table>\n`
  const cases: [string, string, ((d: D) => void)[], string][] = [
    ['typed on, in a cell', cell('ta<hr class="t">tb'), [(d) => opInsert(d.ed, sel(d, '0.0.0.1', 0), 'Q')], cell('ta<p>Q</p><hr class="t">tb')],
    ['the text before it deleted, up to it, in a cell', cell('ta<hr class="t">tb'), [(d) => opDelete(d.ed, sel(d, '0.0.0.0', 0, '0.0.0.1', 0))], cell('<hr class="t">tb')],
    ['deleted, in a cell', cell('ta<hr class="t">tb'), [(d) => opBackspace(d.ed, sel(d, '0.0.0.1', 0))], cell('ta<p>tb</p>')],
    ['deleted, and an empty line made behind it, in a cell', cell('ta<hr>tb'), [(d) => opEnter(d.ed, sel(d, '0.0.0.2', 0)), (d) => opDelete(d.ed, sel(d, '0.0.0.1', 0, '0.0.0.2', 0))], cell('ta<p><br></p>tb')],
    ['typed on, alone', 'a\n\n<hr>\n\nb\n', [(d) => opInsert(d.ed, sel(d, '1', 0), 'Q')], 'a\n\n<p>Q</p>\n<hr>\n\nb\n'],
    ['typed on, and Enter behind that, alone', 'a\n\n<hr>\n\nb\n', [(d) => opInsert(d.ed, sel(d, '1', 0), 'Q'), (d) => opEnter(d.ed, sel(d, '1', 1))], 'a\n\n<p>Q</p>\n<hr>\n\nb\n'],
    ['typed on a rule of Markdown before one of HTML', 'a\n\n---\n\n<hr>\n', [(d) => opInsert(d.ed, sel(d, '1', 0), 'Q')], 'a\n\nQ\n\n<hr>\n'],
  ]
  const got: [string, unknown][] = []
  for (const [what, md, steps] of cases)
    got.push([what, await edited(md, async (d) => {
      for (const step of steps) {
        step(d)
        await d.settle()
      }
    })])
  expect(got).toEqual(cases.map(([what, , , text]) => [what, { text, lost: [] }]))
})

test('an edit in a long block of HTML is saved in time that goes with its size', async () => {
  const time = async (n: number) => {
    const md = `<div>\n${'<p>word</p>\n<hr>\n'.repeat(n)}</div>\n`
    const d = await open(md)
    const opened = (await d.client.call('text.reread', md, 'a.md')) as Block[]
    opInsert(d.ed, sel(d, '2', 0), 'Q')
    await d.settle()
    const from = performance.now()
    const { text } = saveMarkdown(md, d.st.blocks, new Map(), undefined, opened)
    const took = performance.now() - from
    d.close()
    expect(text).toBe(md.replace('word</p>\n<hr>\n<p>word', 'word</p>\n<hr>\n<p>Qword'))
    return took
  }
  await time(200)
  const small = await time(1000)
  expect(await time(4000)).toBeLessThan(Math.max(9 * small, 800))
}, 60_000)

test('the save of a table of HTML takes time that goes with its size', async () => {
  const time = async (rows: number) => {
    const md = `<table>\n${'<tr><td>a</td></tr>\n'.repeat(rows)}</table>\n`
    const d = await open(md)
    const from = performance.now()
    saveMarkdown(md, d.st.blocks, new Map(), (t) => docxBodyHtml([t], new Map(), 'file'))
    const took = performance.now() - from
    d.close()
    return took
  }
  await time(500)
  const small = await time(2000)
  expect(await time(8000)).toBeLessThan(Math.max(9 * small, 1500))
}, 60_000)

// ---------------------------------------------------------------- at random

let seed = 1
const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
const pick = <T>(a: T[]) => a[rnd(a.length)]
let made = 0
const w = () => `w${(made++).toString(36)}`
const ws = () => Array.from({ length: 1 + rnd(3) }, w).join(' ')
const inline = (): string =>
  pick([
    ws, ws,
    () => `${w()}<br>${w()}`,
    () => `${w()} <!-- ${w()} --> ${w()}`,
    () => `<!-- ${w()} -->${w()}`,
    () => `${w()} <u>${ws()}</u> ${w()}`,
    () => `<kbd>${w()}</kbd>+<kbd>${w()}</kbd>`,
    () => `<mark>${w()} <b>${w()}</b></mark> ${w()}`,
    () => `<small>*${w()}*</small> ${w()}`,
    () => `<span id="${w()}">${ws()}</span>`,
    () => `<a href="http://e.com/${w()}" title="t">${w()}</a> ${w()}`,
    () => `${w()}<sup>${w()}</sup>`,
    () => `<img src="http://e.com/${w()}.png" alt="${w()}" width="10"> ${w()}`,
    () => `${w()} <b>${w()}`,
    () => `${w()} <img src="${PNG}" width="10"> ${w()}`,
    () => `**${w()} <i>${w()}</i>** ${w()}`,
  ])()
const block = (): string =>
  pick([
    inline, inline, inline,
    () => `${inline()}\n${inline()}`,
    () => `# ${inline()}`,
    () => `> ${inline()}`,
    () => `- ${inline()}\n- ${inline()}`,
    () => `| ${w()} | ${w()} |\n|---|---|\n| ${inline()} | ${inline()} |`,
    () => `<!-- ${ws()} -->`,
    () => `<div align="center">\n  <b>${w()}</b> ${w()}<br>\n  ${w()}\n</div>`,
    () => `<p>${ws()}</p>\n<p class="c">${w()} <em>${w()}</em></p>`,
    () => `<details>\n<summary>${w()}</summary>\n\n${inline()}\n\n</details>`,
    () => `<ul>\n  <li>${ws()}</li>\n  <li>${w()}</li>\n</ul>`,
    () => `<table>\n<tr><td>${w()}</td><td>${w()}<br>${w()}</td></tr>\n</table>`,
    () => `<script>\n${w()}()\n</script>`,
    () => `<div align="center">\n\n${inline()}\n\n${inline()}\n\n</div>`,
    () => `<div align="right">`,
    () => `</div>`,
    () => `<p>${w()}</p>\n<hr>\n<p>${w()}</p>`,
    () => `<table>\n<tr><td>${w()}<hr>${ws()}</td><td><p>${w()}</p>${w()}</td></tr>\n</table>`,
    () => `<div>\n${w()}\n<hr class="h">\n${w()}<p>${w()}</p>${w()}\n</div>`,
    () => pick(['---', '<hr>', `${ws()}\n\n---`, `<p>${w()}</p>\n\n---`]),
  ])()

type Log = string[]
async function op(d: D, log: Log) {
  const paras = all(d)
  if (!paras.length) return
  const i = rnd(paras.length)
  const [pa, p] = paras[i]
  const text = tx(p)
  const o = rnd(3) === 0 ? 0 : rnd(3) === 0 ? text.length : rnd(text.length + 1)
  const kind = pick(['type', 'type', 'type', 'enter', 'bksp', 'delsel', 'delsel'])
  if (kind === 'type') {
    const t = pick(['Q', ' Q ', '<br>', '*', '<!-- ', '&', '|'])
    log.push(`type ${pa}@${o} ${JSON.stringify(t)}`)
    opInsert(d.ed, sel(d, pa, o), t)
  } else if (kind === 'enter') {
    log.push(`enter ${pa}@${o}`)
    opEnter(d.ed, sel(d, pa, o))
  } else if (kind === 'bksp') {
    log.push(`bksp ${pa}@${o}`)
    opBackspace(d.ed, sel(d, pa, o))
  } else {
    const [pb, q] = paras[Math.min(paras.length - 1, i + (rnd(4) ? 0 : 1))]
    const b = pb === pa ? o + rnd(text.length - o + 1) : rnd(tx(q).length + 1)
    log.push(`delete ${pa}@${o}..${pb}@${b}`)
    opDelete(d.ed, sel(d, pa, o, pb, b))
  }
  await d.settle()
}

/** what each paragraph says, a character at a time: its text, and what of its look every part of a file holds */
const says = (d: D) =>
  all(d)
    .flatMap(([, p], i, paras) => {
      const text = (p.runs as any[])
        .map((r) => (r.t === 'text' ? [...r.text].map((c: string) => (/\s/.test(c) ? ' ' : `${c}${+!!r.s.i}${+!!r.s.strike}${r.href ?? ''}`)).join('') : '\uFFFC'))
        .join('')
        .replace(/ *(\uFFFC) */g, '$1')
        // (a page shows one space for several)
        .replace(/ +/g, ' ')
        .trim()
        // (and how it is aligned, where it says something)
        .replace(/^(?=.)/, p.ps.align && p.ps.align !== 'left' ? `${p.ps.align}: ` : '')
      // (a rule is a paragraph with a line under it: one that has text now is the text and the rule, but for one right
      // before another rule: the page draws one line under the two)
      return p.ps.bBottom && !(text && paras[i + 1]?.[1].ps.bBottom) ? [text, 'a rule'] : [text]
    })
    .filter(Boolean)
    .filter((x, i, said) => x !== 'a rule' || said[i - 1] !== x)

/** what is wrong with seed `s`; undefined: nothing */
async function run(s: number): Promise<string | undefined> {
  seed = s * 7919 + 13
  made = 0
  rnd(10)
  let md = Array.from({ length: 1 + rnd(5) }, block).join('\n\n') + '\n'
  if (!rnd(5)) md = md.replace(/\n/g, '\r\n')
  const log: Log = []
  const told = (what: string, out: string) => `seed ${s}, ${what}: ${JSON.stringify(md)} ${log.join(' ; ')} -> ${JSON.stringify(out)}`
  const d = await open(md)
  try {
    const clean = await save(md, d)
    if (clean.text !== md || clean.lost.length) return told('unedited', clean.text)
    for (let i = 1 + rnd(3); i > 0; i--) await op(d, log)
    const { text, lost } = await save(md, d)
    const again = await open(text)
    const differs = JSON.stringify(says(again)) !== JSON.stringify(says(d))
    again.close()
    if (!lost.length && differs) return told('a loss not named', text)
    // one edit: the blocks of the file before and behind what it touched are byte for byte
    if (log.length === 1) {
      // (the blank line between two tags of elements around says nothing)
      const blocks = (t: string) => t.replace(/\r/g, '').trim().split(/\n\n+|\n(?=<\/?div)/)
      const [was, now] = [blocks(md), blocks(text)]
      let head = 0
      while (head < was.length && was[head] === now[head]) head++
      let tail = 0
      while (tail < was.length - head && was[was.length - 1 - tail] === now[now.length - 1 - tail]) tail++
      // (an edit is in one or two paragraphs that are beside each other: of one block of the file, or of two, and what of the file shows nothing between them)
      const changed = was.slice(head, was.length - tail).filter((b) => !/^\s*(<!--[\s\S]*?-->|<script>[\s\S]*?<\/script>|<\/?details>|<\/?div[^>]*>|<summary>.*<\/summary>)\s*$/.test(b))
      if (changed.length > 3) return told(`${changed.length} blocks rewritten`, text)
    }
    for (let i = 0; i < 20; i++) {
      d.ed.undo()
      await d.settle()
    }
    const undone = await save(md, d)
    if (undone.text !== md) return told('undone, other bytes', undone.text)
    return undefined
  } catch (e) {
    return told('threw', String((e as Error).stack).slice(0, 600))
  } finally {
    d.close()
  }
}

test('random files with HTML, edited, saved and opened again: the same document', async () => {
  const bad: string[] = []
  const [from, seeds] = [Number(process.env.MD_FROM ?? 1), Number(process.env.MD_SEEDS ?? 100)]
  for (let s = from; s < from + seeds; s++) {
    const found = await run(s)
    if (found) bad.push(found)
  }
  if (process.env.MD_SEEDS) console.log(bad.length, 'seeds failed')
  expect(bad.slice(0, 5)).toEqual([])
}, 600_000)

// ---------------------------------------------------------------- hostile files

const HOSTILE: [string, (n: number) => string][] = [
  ['tags with no end', (n) => '<b>x '.repeat(n)],
  ['elements one in another', (n) => `${'<b>'.repeat(n)}x${'</b>'.repeat(n)}`],
  ['one in another, ends crossed', (n) => `${'<b><i>'.repeat(n)}x${'</b></i>'.repeat(n)}`],
  ['nothing in them', (n) => `a ${'<span></span>'.repeat(n)} b`],
  ['comments', (n) => `a ${'<!-- c --> '.repeat(n)}b`],
  ['line breaks', (n) => `a${'<br>b'.repeat(n)}`],
  ['comments with no end', (n) => 'a <!-- '.repeat(n)],
  ['scripts with no end', (n) => 'a <script> '.repeat(n)],
  ['tags with no ">"', (n) => 'a <b x="'.repeat(n)],
  ['a block of divs one in another', (n) => `${'<div>'.repeat(n)}x${'</div>'.repeat(n)}`],
  ['a block with no end', (n) => `<!--\n${'x\n\n'.repeat(n)}`],
  ['pictures', (n) => '<img src=x onerror=alert(1)> '.repeat(n)],
  ['links', (n) => '<a href="&#x6A;ava&#9;script:alert(1)">x</a> '.repeat(n)],
]

describe('a hostile file', () => {
  for (const [what, of] of HOSTILE)
    // (a save after an edit of one long paragraph of thousands of `<` takes the square of its size, on main too: not timed here)
    test(`${what}: opened and saved in time that goes with its size`, async () => {
      const time = async (n: number) => {
        const md = `${of(n)}\n`
        const from = performance.now()
        const d = await open(md)
        const out = await save(md, d)
        const took = performance.now() - from
        expect(out.text).toBe(md)
        const [pa, p] = all(d)[0] ?? []
        if (pa !== undefined && n <= 1000) {
          opInsert(d.ed, sel(d, pa, tx(p).length), 'Q')
          await save(md, d)
        }
        expect(all(d).flatMap(([, q]) => q.runs.map((r: any) => r.href).filter((h: string | undefined) => h && !/^(https?:|x$)/.test(h)))).toEqual([])
        d.close()
        return took
      }
      await time(200)
      let small = await time(1000)
      let large = await time(4000)
      // (a computer busy with other work can hold up any one run: the quickest of a few is what the work itself takes)
      for (let i = 0; i < 4 && large >= Math.max(9 * small, 1500); i++) {
        small = Math.min(small, await time(1000))
        large = Math.min(large, await time(4000))
      }
      // (four times the file: well under the sixteen times of a time that goes with its square)
      expect(large).toBeLessThan(Math.max(9 * small, 1500))
    }, 120_000)

  test('10,000 elements one in another', async () => {
    for (const md of [`${'<span>'.repeat(10_000)}x${'</span>'.repeat(10_000)}\n`, `${'<div>\n'.repeat(10_000)}x\n${'</div>\n'.repeat(10_000)}`]) {
      const d = await open(md)
      expect((await save(md, d)).text).toBe(md)
      d.close()
    }
  }, 60_000)

  test('nothing of one is markup of the page', () => {
    for (const md of ['<img src=x onerror=alert(1)>', '<a href="javascript:alert(1)">x</a>', '<a href="  javascript:alert(1)">x</a>', '<a href="java\tscript:alert(1)">x</a>', '<a href="&#x6A;avascript:alert(1)">x</a>', '<a href="&#0000106avascript:alert(1)">x</a>', '<div>\n<a href="JAVASCRIPT:alert(1)">x</a>\n</div>', '<a href=javascript&colon;alert(1)>x</a>'])
      expect(markdownParas(md).flatMap((p) => p.runs.filter((r) => r.href && /script/i.test(r.href)))).toEqual([])
  })
})

// (every unit of a block of HTML shows something: what shows nothing is no unit, and its lines stay)
test('a block that shows nothing is no paragraph of the document', () => {
  for (const md of ['<!-- c -->\n', '<script>\nx\n</script>\n', '</div>\n'])
    expect(unitsOfSource(md).units.filter((u) => !nothing(u)).map((u) => key(u))).toEqual([])
})
