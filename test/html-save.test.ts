/**
 * A .html file edited as a document and saved: the source is changed where the document was edited, and nowhere else
 * (see src/core/plainmerge.ts). The cases of the reports, then random files with random edits.
 */
import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { plainer, saveHtml } from '../src/core/htmlcheck'
import { readPage } from '../src/core/plain'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { CollabHub } from '../src/collab/hub'
import { registerHost } from '../src/collab/hosts'
import { startCollab, type Collab } from '../src/collab'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opEnter, opInsert } from '../src/react/edit/input'
import { docxBodyHtml } from '../src/react/file/text'

type Text = Extract<Paragraph['runs'][number], { t: 'text' }>
type Change = (blocks: any[]) => void
/** what the editor gives a paragraph of each kind */
const psOf = async (src: string): Promise<any> => (await blocksOf(src))[0].ps

async function blocksOf(text: string, name = 'a.html'): Promise<any[]> {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new TextEncoder().encode(text), { name })
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
}

const save = (src: string, blocks: Block[]) => saveHtml(src, blocks, (t) => docxBodyHtml([t]), new Map(), (t) => blocksOf(t))
const [NORMAL, HEADING, ITEM] = [await psOf('<p>x</p>'), await psOf('<h2>x</h2>'), await psOf('<ul><li>x</li></ul>')]

async function saved(src: string, change: Change = () => {}): Promise<string> {
  const blocks = await blocksOf(src)
  change(blocks)
  const { text, lost } = await save(src, blocks)
  expect(lost).toEqual([])
  return text
}

const txt = (b: any): string => (b.t === 'p' ? b.runs.map((r: any) => r.text ?? '').join('') : '')
const find = (bs: any[], s: string) => bs.findIndex((b) => txt(b).includes(s))
/** runs cut at a place in the paragraph's text */
function cutRuns(runs: Text[], at: number): [Text[], Text[]] {
  const a: Text[] = []
  const b: Text[] = []
  let n = 0
  for (const r of runs) {
    const l = r.text.length
    if (n + l <= at) a.push(r)
    else if (n >= at) b.push(r)
    else {
      a.push({ ...r, text: r.text.slice(0, at - n) })
      b.push({ ...r, text: r.text.slice(at - n) })
    }
    n += l
  }
  return [a, b]
}
let nextPid = 1000
/** `add` typed after `after` */
const type = (after: string, add: string): Change => (bs) => {
  const p = bs[find(bs, after)]
  const [a, b] = cutRuns(p.runs, txt(p).indexOf(after) + after.length)
  a[a.length - 1] = { ...a[a.length - 1], text: a[a.length - 1].text + add }
  p.runs = [...a, ...b]
}
/** Enter after `after` */
const enter = (after: string): Change => (bs) => {
  const i = find(bs, after)
  const p = bs[i]
  const [a, b] = cutRuns(p.runs, txt(p).indexOf(after) + after.length)
  const heading = !b.length && p.ps.outline !== undefined
  bs.splice(i, 1, { ...p, runs: a }, { ...p, pid: nextPid++, from: p.from ?? p.pid, ps: heading ? {} : { ...p.ps }, runs: b })
}
/** a paragraph typed after the one reading `after`, with Enter at its end */
const added = (after: string, text: string): Change => (bs) => {
  enter(after)(bs)
  const p = bs[find(bs, after) + 1]
  p.runs = [{ t: 'text', text, s: {} }]
}
const join = (second: string): Change => (bs) => {
  const i = find(bs, second)
  bs.splice(i - 1, 2, { ...bs[i - 1], runs: [...bs[i - 1].runs, ...bs[i].runs] })
}
const remove = (s: string): Change => (bs) => void bs.splice(find(bs, s), 1)
const look = (word: string, change: (r: Text) => void): Change => (bs) => {
  const p = bs[find(bs, word)]
  const [a, rest] = cutRuns(p.runs, txt(p).indexOf(word))
  const [mid, c] = cutRuns(rest, word.length)
  p.runs = [...a, ...mid.map((r) => (change((r = { ...r, s: { ...r.s } })), r)), ...c]
}

describe('one word typed into a block keeps everything around it (#231)', () => {
  const cases: [string, string, Change, string][] = [
    ['a code block stays preformatted', '<body>\n<pre class="language-js">  let a = 1\n  // Edit me</pre>\n</body>\n', type('Edit me', ' EDITED'), 'Edit me EDITED'],
    ['a form keeps its field and button', '<form action="/s" method="post"><label for="n">Edit me</label><input id="n" name="n"><button type="submit">Send</button></form>\n', type('Edit me', ' EDITED'), 'Edit me EDITED'],
    ['a list keeps its start and kind of number', '<ol start="5" type="a">\n  <li>Edit me</li>\n  <li>two</li>\n</ol>\n', type('Edit me', ' EDITED'), 'Edit me EDITED'],
    ['a picture, class, id, abbr and entities', '<p class="x" id="y">see <img src="http://r/1.png" alt=p> <abbr title="t">HTML</abbr> Edit me &copy; &amp;c</p>\n', type('Edit me', ' EDITED'), 'Edit me EDITED'],
    ['a table', '<table class="t">\n<tr><td>a</td><td>Edit me</td></tr>\n</table>\n', (bs) => void (bs[0].rows[0].cells[1].blocks[0].runs[0].text += ' EDITED'), 'Edit me EDITED'],
    ['a comment and CRLF', '<p>one <!-- c --> two</p>\r\n<p>Edit me</p>\r\n', type('Edit me', ' EDITED'), 'Edit me EDITED'],
    ['a BOM, upper case, tags left open', '\uFEFF<UL>\n<LI>Edit me\n<LI>two\n</UL>\n<P>para\n<P>next', type('Edit me', ' EDITED'), 'Edit me EDITED'],
    ['a script with </p> in a string, a template', '<p>Edit me<script>var a = "</p>"</script></p>\n<template><p>t</p></template>\n<noscript><p>n</p></noscript>\n<!--[if IE]><p>ie</p><![endif]-->\n', type('Edit me', ' EDITED'), 'Edit me EDITED'],
  ]
  for (const [name, src, change, now] of cases) {
    test(name, async () => {
      expect(await saved(src)).toBe(src)
      expect(await saved(src, change)).toBe(src.replace('Edit me', now))
    })
  }

  test('a diagram block stays as it is written', async () => {
    const src = '<p>x</p>\n<pre class="mermaid">graph TD; A-->B</pre>\n<p>y</p>'
    expect(await saved(src, type('y', '!'))).toBe(src.replace('>y<', '>y!<'))
  })

  test('text typed is text, not markup', async () => {
    expect(await saved('<p>a</p>\n', type('a', '<script>x</script>&amp;'))).toBe('<p>a&lt;script&gt;x&lt;/script&gt;&amp;amp;</p>\n')
    const linked = await saved('<p>a b</p>', look('b', (r) => Object.assign(r, { href: 'https://e.example/?a="><script>' })))
    expect(linked).toBe('<p>a <a href="https://e.example/?a=&quot;&gt;&lt;script&gt;">b</a></p>')
  })
})

describe('where a save puts things (#575)', () => {
  const PAGE = '<html>\n<body>\n  <p>one</p>\n  <p>two</p>\n</body>\n</html>\n'

  test('a paragraph typed at the end is inside the body, and no line break is added at each save', async () => {
    const once = await saved(PAGE, added('two', 'three'))
    expect(once).toBe(PAGE.replace('<p>two</p>\n', '<p>two</p>\n  <p>three</p>\n'))
    expect(await saved(once)).toBe(once)
    expect(await saved(once, type('three', '!'))).toBe(once.replace('three', 'three!'))
  })

  const cases: [string, string, Change, string][] = [
    ['a list item', '<ul class="c">\n  <li id="a">one</li>\n</ul>\n', added('one', 'new'), '<ul class="c">\n  <li id="a">one</li>\n  <li>new</li>\n</ul>\n'],
    ['the last paragraph of a box', '<div class="w">\n  <p>a</p>\n</div>\n', added('a', 'b'), '<div class="w">\n  <p>a</p>\n  <p>b</p>\n</div>\n'],
    ['a file on one line', '<html><body><p>a</p></body></html>', added('a', 'b'), '<html><body><p>a</p><p>b</p></body></html>'],
    ['split: the id stays with the first', '<p class="x" id="y"><b>bold, text</b> tail</p>\n', enter('bold,'), '<p class="x" id="y"><b>bold,</b></p>\n<p class="x"><b>&nbsp;text</b> tail</p>\n'],
    ['join keeps the comment between', '<p>one <i>i</i></p>\n<!-- c -->\n<p><b>two</b></p>\n', join('two'), '<p>one <i>i</i><b>two</b></p>\n<!-- c -->\n'],
    ['a paragraph deleted', '<p>one</p>\n<p>two</p>\n<p>three</p>\n', remove('two'), '<p>one</p>\n<p>three</p>\n'],
    ['the only item of a list deleted', '<p>one</p>\n<ul>\n  <li>two</li>\n</ul>\n<p>three</p>\n', remove('two'), '<p>one</p>\n<p>three</p>\n'],
    ['a word made bold', '<p>one two three</p>', look('two', (r) => (r.s.b = true)), '<p>one <strong>two</strong> three</p>'],
    ['bold taken off the end of an element', '<p><strong>three four</strong></p>', look('four', (r) => (r.s.b = false)), '<p><strong>three </strong>four</p>'],
    ['a link taken off a part', '<p>go <a href="http://a/" rel=x>here now</a></p>', look('now', (r) => { delete r.href; delete r.s.u; delete r.s.color }), '<p>go <a href="http://a/" rel=x>here </a>now</p>'],
    ['all the text of a form line', '<p><label for=x>ab</label> <input></p>', (bs) => void (bs[0].runs = []), '<p><label for=x></label> <input></p>'],
    ['a paragraph moved', '<p class=a>one</p>\n<p class=b>two</p>\n', (bs) => void bs.push(...bs.splice(0, 1)), '<p class=b>two</p>\n<p class=a>one</p>\n'],
    ['a list item made a paragraph, the numbering going on', '<ol>\n  <li>a</li>\n  <li>b</li>\n  <li>c</li>\n</ol>\n', (bs) => void Object.assign(bs[1], { lst: undefined, marker: undefined, ps: NORMAL }), '<ol>\n  <li>a</li>\n  </ol>\n<p>b</p>\n<ol start="3">\n  <li>c</li>\n</ol>\n'],
    ['a paragraph made a list item', '<p>a</p>\n<p>b</p>\n<p>c</p>\n', (bs) => void Object.assign(bs[1], { lst: 'bullet', ps: ITEM }), '<p>a</p>\n<ul>\n<li>b</li>\n</ul>\n<p>c</p>\n'],
    ['all of a list numbered', '<ul class="k">\n  <li>a</li>\n  <li>b</li>\n</ul>\n', (bs) => bs.forEach((b) => (b.lst = 'number')), '<ol class="k">\n  <li>a</li>\n  <li>b</li>\n</ol>\n'],
    ['a heading made a paragraph', '<h2 class=t>Title</h2>\n', (bs) => void Object.assign(bs[0], { ps: NORMAL, runs: [{ t: 'text', text: 'Title', s: {} }] }), '<p class=t>Title</p>\n'],
    ['typed after a line break: behind the white space of the source there', '<p>a<br>\n  <b>b</b></p>', type('a\n', 'x '), '<p>a<br>\n  x <b>b</b></p>'],
    ['a space typed after a line break shows, once', '<p>a<br>\n  <b>b</b></p>', type('a\n', ' '), '<p>a<br>\n  &nbsp;<b>b</b></p>'],
    ['a space taken out: one that was hidden behind it, alone in an element, does not come in its place', '<p>one <b> </b>two</p>', (bs) => void (bs[0].runs[0].text = 'onetwo'), '<p>one<b></b>two</p>'],
    ['a no-break space taken out between two spaces: the one the source has behind them stays hidden', '<p>a <b>&nbsp; </b> b</p>', (bs) => void (bs[0].runs[1].text = ' '), '<p>a <b>&nbsp;</b>b</p>'],
    ['a line break taken out: no space comes in its place', '<p>a<br>\n  <b>b</b></p>', (bs) => void (bs[0].runs[0].text = 'a'), '<p>a<b>b</b></p>'],
    ['words taken out leave no space a browser would drop', '<p>a big dog</p>', (bs) => void (bs[0].runs[0].text = 'a  dog '), '<p>a &nbsp;dog&nbsp;</p>'],
  ]
  for (const [name, src, change, want] of cases) {
    test(name, async () => void expect(await saved(src, change)).toBe(want))
  }

  test('text before and behind a paragraph that is deleted does not run together', async () => {
    const gone: Change = (bs) => void bs.splice(find(bs, 'gone'), 1)
    expect(await saved('<div>one<p>gone</p>two</div>\n', gone)).toBe('<div>one<p>two</p></div>\n')
    expect(await saved('<div>one <b>1</b><ul><li>gone</li></ul><i>two</i> 2</div>\n', gone)).toBe('<div>one <b>1</b><p><i>two</i> 2</p></div>\n')
    expect(await saved('<p>one</p><p>gone</p><p>two</p>\n', gone)).toBe('<p>one</p><p>two</p>\n')
  })

  test('an edit undone by hand gives the bytes of the file back', async () => {
    const src = '<p>one <b class=k>two</b>  &copy;</p>\r\n'
    expect(await saved(src, (bs) => { const was = structuredClone(bs[0].runs); type('one', 'X')(bs); look('two', (r) => (r.s.b = false))(bs); bs[0].runs = was })).toBe(src)
  })

  test('what the file cannot be given is said', async () => {
    const blocks = await blocksOf('<pre>a\nb</pre>')
    Object.assign(blocks[0], { ps: { outline: 1 } })
    expect((await save('<pre>a\nb</pre>', blocks)).lost).toEqual(['a b'])
  })
})

let seed = 1
const rnd = (n: number) => { seed = (seed * 16807) % 2147483647; return seed % n }
const pick = <T>(a: T[]) => a[rnd(a.length)]
const word = () => pick(['alpha', 'beta', 'gamma', 'delta', 'x', 'and', '&amp;', '&copy;', 'caf\u00e9', 'a&nbsp;b', '&lt;tag&gt;', '\u{1F600}'])
const words = () => Array.from({ length: 1 + rnd(4) }, word).join(pick([' ', ' ', '  ', '\n', ' <!-- c --> ']))
const inline = (d = 0): string =>
  Array.from({ length: 1 + rnd(3) }, () => {
    const inner = d < 2 && rnd(3) === 0 ? inline(d + 1) : words()
    return pick([inner, inner, inner, `<b>${inner}</b>`, `<em class=q>${inner}</em>`, `<a href="http://a/?x=1&amp;y=2" id=k${rnd(99)}>${inner}</a>`, `<span style="color:#ff0000">${inner}</span>`, `<abbr title='t'>${inner}</abbr>`, `${inner}<input name=n>`, `<img src="http://r/x.png">${inner}`, `${inner}<br>${words()}`, `<u>${inner}</u>`])
  }).join(pick([' ', ' ', '', '\n  ']))
let eol = '\n'
const block = (d = 0): string =>
  pick([
    () => `<p${pick(['', ' class="c"', ' id=i' + rnd(999)])}>${inline()}</p>`,
    () => `<p>${inline()}</p>`,
    () => `<P>${inline()}`,
    () => `<h${1 + rnd(6)}>${inline()}</h${1}>`.replace(/<h(\d)>([^]*)<\/h1>/, '<h$1>$2</h$1>'),
    () => `<ul class=l>\n  ${Array.from({ length: 1 + rnd(3) }, () => `<li>${inline()}</li>`).join('\n  ')}\n</ul>`,
    () => `<ol start="${1 + rnd(5)}">${Array.from({ length: 1 + rnd(3) }, () => `<li>${inline()}${rnd(2) ? '</li>' : ''}`).join(pick(['\n', '']))}</ol>`,
    () => (d < 2 ? `<div class=w${rnd(9)}>\n${block(d + 1)}\n${block(d + 1)}\n</div>` : `<div>${inline()}</div>`),
    () => `<!-- note -->`,
    () => `<script>var a = "</p>"</script>`,
    () => `<form action="/s"><label for=n>${words()}</label><input id=n></form>`,
    () => `<pre class="language-js">  ${word()}\n  ${word()}</pre>`,
    () => `<blockquote>${inline()}</blockquote>`,
    () => inline(),
    () => {
      const cols = 1 + rnd(3)
      const open = !rnd(3)
      const row = () => `<tr>${Array.from({ length: cols }, () => `<${pick(['td', 'th', 'td class=c'])}>${pick([inline(), inline(), '', `<p>${words()}</p>`])}${open ? '' : '</td>'}`).join('')}${open ? '' : '</tr>'}`
      const rows = Array.from({ length: 1 + rnd(3) }, row).join(pick(['\n', '']))
      return `<table class=t border=1>${pick([rows, `<tbody>\n${rows}\n</tbody>`, `<caption>${word()}</caption>\n${rows}`])}\n</table>`
    },
  ])()
const file = () => {
  eol = pick(['\n', '\n', '\r\n'])
  let body = Array.from({ length: 1 + rnd(6) }, () => block()).join(pick(['\n', '\n\n', '']))
  body = pick([body, `<html>\n<head><title>t</title></head>\n<body>\n${body}\n</body>\n</html>\n`, `<!doctype html><body>${body}</body>`, `\uFEFF<body>\n${body}\n</body>\n`])
  return body.replace(/\n/g, eol)
}

/** where each paragraph of a file stands: its element, or (text in a box) what its runs are read from */
function paragraphSpans(src: string): [number, number][] {
  const from = new Map<any, any>()
  return readPage(src, from).paras.map((p: any) => {
    const nodes = p.runs.map((r: any) => from.get(r)).filter(Boolean)
    if (!nodes.length) return [p.el.from, p.el.to]
    let top = nodes[0].parent
    while (!['P', 'LI', 'PRE', 'DIV', 'BLOCKQUOTE', 'FORM', 'BODY', '#ROOT', 'HTML', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6'].includes(top.tagName)) top = top.parent
    return [top.from, top.to]
  })
}

let pid = 5000
const chars = (p: any) => p.runs.flatMap((r: any) => (r.t === 'text' ? Array.from(r.text as string).map((t: string) => ({ ...r, text: t })) : [r]))
const paras = (bs: any[]) => bs.map((b, i) => [b, i] as const).filter(([b]) => b.t === 'p')
/** the lists of blocks of a document: the page's own, and those of its cells */
const lists = (bs: any[]): any[][] => [bs, ...bs.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r: any) => r.cells.flatMap((c: any) => lists(c.blocks))) : []))]
function edit(all: any[], log: string[]) {
  const table = all.find((b) => b.t === 'tbl')
  if (table && !rnd(6)) {
    const what = pick(['row added', 'row deleted', 'column deleted'])
    log.push(what)
    const y = rnd(table.rows.length)
    if (what === 'row added') table.rows.splice(y + 1, 0, { cells: table.rows[y].cells.map((c: any) => ({ ...c, rowSpan: 1, blocks: [{ t: 'p', pid: pid++, ps: NORMAL, runs: [{ t: 'text', text: 'row ' + rnd(99), s: {} }] }] })) })
    else if (what === 'row deleted') table.rows.length > 1 && table.rows.splice(y, 1)
    else if (table.rows.every((r: any) => r.cells.length > 1)) table.rows.forEach((r: any) => r.cells.shift())
    return
  }
  const bs = pick(lists(all).filter((l) => paras(l).length))
  const [p, i] = pick(paras(bs))
  const cs = chars(p)
  const at = rnd(cs.length + 1)
  const op = pick(['type', 'type', 'delete', 'enter', 'join', 'delpara', 'bold', 'italic', 'newpara', 'list', 'unlist', 'heading', 'link'])
  log.push(`${op} p${i} @${at}`)
  const like = () => ({ ...(cs[at - 1] ?? cs[at] ?? { t: 'text', s: { sz: 11, font: 'Calibri' } }) })
  if (op === 'type') cs.splice(at, 0, ...pick(['Z', ' Q ', 'new words', '<i>&x']).split('').map((t: string) => ({ ...like(), t: 'text', text: t, math: undefined })))
  else if (op === 'delete') cs.splice(at, 1 + rnd(5))
  else if (op === 'enter') {
    const rest = cs.splice(at)
    const h = !rest.length && p.ps.outline !== undefined
    bs.splice(i + 1, 0, { ...p, pid: pid++, from: p.from ?? p.pid, ps: h ? NORMAL : { ...p.ps }, runs: rest })
  } else if (op === 'join') {
    if (bs[i - 1]?.t !== 'p') return
    bs[i - 1] = { ...bs[i - 1], runs: [...bs[i - 1].runs, ...p.runs] }
    bs.splice(i, 1)
    return
  } else if (op === 'delpara') {
    if (bs.length > 1) bs.splice(i, 1)
    return
  } else if (op === 'bold' || op === 'italic') {
    const k = op === 'bold' ? 'b' : 'i'
    for (let x = at; x < Math.min(cs.length, at + 4); x++) if (cs[x].t === 'text') cs[x] = { ...cs[x], s: { ...cs[x].s, [k]: !cs[x].s[k] } }
  } else if (op === 'link') {
    for (let x = at; x < Math.min(cs.length, at + 4); x++) if (cs[x].t === 'text') cs[x] = { ...cs[x], href: 'http://n/', s: { ...cs[x].s, u: 'single', color: '#0563c1' } }
  } else if (op === 'newpara') {
    bs.splice(i + 1, 0, { t: 'p', pid: pid++, from: p.from ?? p.pid, ps: p.lst ? { ...p.ps } : NORMAL, lst: p.lst, marker: p.marker, runs: [{ t: 'text', text: 'fresh ' + rnd(99), s: { sz: 11, font: 'Calibri' } }] })
  } else if (op === 'list') {
    if (p.ps.outline === undefined) (p.lst = pick(['bullet', 'number'])), (p.ps = ITEM)
  } else if (op === 'unlist') (p.lst = undefined), (p.ps = p.ps.outline === undefined ? NORMAL : p.ps)
  else if (op === 'heading') {
    if (!p.lst) { p.ps = { ...HEADING, outline: 1 }; for (let x = 0; x < cs.length; x++) if (cs[x].t === 'text') cs[x] = { ...cs[x], s: { ...cs[x].s, b: true, sz: 16, color: cs[x].href ? cs[x].s.color : '#1f3864' } } }
  }
  p.runs = cs.reduce((out: any[], r: any) => { const l = out[out.length - 1]; if (l && l.t === 'text' && r.t === 'text' && l.href === r.href && JSON.stringify(l.s) === JSON.stringify(r.s)) l.text += r.text; else out.push({ ...r }); return out }, [])
}

/** what an open document shows */
function shown(bs: any[]): string[] {
  return bs.flatMap((b): string[] => {
    if (b.t === 'tbl') return b.rows.flatMap((r: any, y: number) => r.cells.flatMap((c: any, x: number) => shown(c.blocks).map((s) => `${y}.${x} ${s}`)))
    if (b.t !== 'p') return []
    let s = ''
    let space = false
    for (const r of b.runs) {
      if (r.t === 'ref' && r.math) { s += 'M'; continue }
      if (r.t !== 'text' && r.t !== 'ref') continue
      const look = `${+!!r.s.b}${+!!r.s.i}${+(!r.href && !!r.s.u && r.s.u !== 'none')}${r.href ?? ''}`
      for (const c of r.text) {
        if (' \u00a0\t'.includes(c)) { space = true; continue }
        if (space && s && !s.endsWith('\n') && c !== '\n') s += ' '
        space = false
        s += c === '\n' ? '\n' : c + look + ';'
      }
    }
    return s ? [`${b.ps.outline ?? ''}|${b.lst ?? ''}|${s}`] : []
  })
}


test('in a room every copy saves the same file, changed where any of them typed', async () => {
  const src = '<form action="/s">\n  <p class="a">one</p>\n  <ul>\n    <li id="b">two</li>\n  </ul>\n</form>\n'
  const hub = new CollabHub()
  const open = async (name: string) => {
    const client = await DocumentClient.open(new File([src], 'a.html'), { worker: false })
    const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
    client.on('docx:blocks', (b) => st.blocks.push(...b))
    const done = new Promise<void>((r) => client.on('docx:done', () => r()))
    void client.call('docx.start')
    await done
    const editor = new DocxEditor(client, st, () => {})
    registerHost(client, 'docx', { editor, st })
    return { client, st, editor, collab: startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name } }) }
  }
  const settle = async (cs: Collab[]) => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const a = await open('a')
  await settle([a.collab])
  const b = await open('b')
  await settle([a.collab, b.collab])
  const at = (pid: number, o: number) => ({ a: { pa: String(pid), o }, f: { pa: String(pid), o } })
  opInsert(a.editor, at(0, 3), '!')
  opEnter(b.editor, at(1, 3))
  await settle([a.collab, b.collab])
  const files = [(await save(src, a.st.blocks)).text, (await save(src, b.st.blocks)).text]
  expect(files[0]).toBe(src.replace('one', 'one!').replace('two</li>\n', 'two</li>\n    <li><br></li>\n'))
  expect(files[1]).toBe(files[0])
  for (const c of [a, b]) (c.collab.close(), c.client.destroy())
})

describe('what an HTML file cannot be given is named', () => {
  const picture = '<img src="data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==" width="40" height="40">'
  const resize: Change = (bs) => { const r = bs[0].runs.find((r: any) => r.t === 'img'); r.w *= 2; r.h *= 2 }

  test('a picture made larger', async () => {
    const src = `<p>keep ${picture} me</p>\n`
    const blocks = await blocksOf(src)
    resize(blocks)
    expect((await save(src, blocks)).lost).toEqual(['keep me'])
  })

  test('a comment a host put in', async () => {
    const src = '<p>one two</p>\n<p>three</p>\n'
    const blocks = await blocksOf(src)
    blocks[0].runs[0].cm = ['c1']
    expect((await save(src, blocks)).lost).toEqual(['one two'])
  })

  test('in a Markdown file too: a comment and a picture made larger', async () => {
    const src = 'one two\n\nkeep ![a](data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw==) me\n'
    const blocks = await blocksOf(src, 'a.md')
    expect(plainer(blocks, await blocksOf(src, 'a.md'))).toEqual([])
    blocks[0].runs[0].cm = ['c1']
    const r = blocks[1].runs.find((r: any) => r.t === 'img')
    r.w *= 2
    r.h *= 2
    expect(plainer(blocks, await blocksOf(src, 'a.md'))).toHaveLength(2)
  })

  test('a font and a size (#699): an HTML file is given them, a Markdown file says it is not', async () => {
    for (const [name, value] of [['sz', 14], ['font', 'Georgia']] as const) {
      const html = await saved('<p>First word</p>\n', look('First', (r) => Object.assign(r.s, { [name]: value })))
      expect(html).toContain(String(value))
      const blocks = await blocksOf('First word\n', 'a.md')
      look('First', (r) => Object.assign(r.s, { [name]: value }))(blocks)
      expect(plainer(blocks, await blocksOf('First word\n', 'a.md'))).toHaveLength(1)
    }
  })
})

describe('a table is edited in its cells (#230)', () => {
  const src = '<p>before</p>\n<table class="t" border="1">\n  <caption>Cap</caption>\n  <thead>\n    <tr><th id="h">name</th><th>n</th></tr>\n  </thead>\n  <tbody>\n    <tr class="r"><td>a</td><td><b>1</b></td></tr>\n    <tr><td>b</td><td></td></tr>\n  </tbody>\n</table>\n<p>after</p>\n'
  const table = (bs: any[]) => bs.find((b) => b.t === 'tbl')
  const cell = (bs: any[], y: number, x: number) => table(bs).rows[y].cells[x]
  const p = (text: string) => ({ t: 'p', pid: nextPid++, ps: NORMAL, runs: text ? [{ t: 'text', text, s: {} }] : [] })

  test('is shown as a table', async () => {
    const blocks = await blocksOf(src)
    expect(blocks.map((b) => b.t)).toEqual(['p', 'p', 'tbl', 'p'])
    expect(shown(blocks).filter((s) => /^\d/.test(s)).map((s) => s.slice(0, 3))).toEqual(['0.0', '0.1', '1.0', '1.1', '2.0'])
  })

  const cases: [string, Change, (s: string) => string][] = [
    ['text typed in a cell', (bs) => (cell(bs, 1, 0).blocks[0].runs[0].text = 'aX'), (s) => s.replace('<td>a</td>', '<td>aX</td>')],
    ['text typed in an empty cell', (bs) => (cell(bs, 2, 1).blocks[0].runs = [{ t: 'text', text: 'new', s: {} }]), (s) => s.replace('<td></td>', '<td>new</td>')],
    ['a paragraph added in a cell', (bs) => cell(bs, 1, 0).blocks.push(p('two')), (s) => s.replace('<td>a</td>', '<td>a<p>two</p></td>')],
    ['a cell cleared', (bs) => (cell(bs, 1, 0).blocks[0].runs = []), (s) => s.replace('<td>a</td>', '<td></td>')],
    ['a row added', (bs) => table(bs).rows.splice(2, 0, { cells: [0, 1].map((x) => ({ ...cell(bs, 1, x), blocks: [p(x ? '' : 'mid')] })) }), (s) => s.replace('</b></td></tr>\n', '</b></td></tr>\n    <tr class="r"><td>mid</td><td></td></tr>\n')],
    ['a row deleted', (bs) => table(bs).rows.splice(1, 1), (s) => s.replace('\n    <tr class="r"><td>a</td><td><b>1</b></td></tr>', '')],
    ['a column added', (bs) => table(bs).rows.forEach((r: any, y: number) => r.cells.push({ ...r.cells[1], blocks: [p('c' + y)] })), (s) => s.replace('<th>n</th>', '<th>n</th><th>c0</th>').replace('</b></td>', '</b></td><td>c1</td>').replace('<td></td></tr>', '<td></td><td>c2</td></tr>')],
    ['a column deleted', (bs) => table(bs).rows.forEach((r: any) => r.cells.shift()), (s) => s.replace('<th id="h">name</th>', '').replace('<td>a</td>', '').replace('<td>b</td>', '')],
    ['the table deleted, its caption left', (bs) => bs.splice(2, 1), (s) => s.replace(/\n    <tr[^\n]*<\/tr>/g, '')],
    ['the table and its caption deleted', (bs) => bs.splice(1, 2), () => '<p>before</p>\n<p>after</p>\n'],
    ['a paragraph typed after it', (bs) => bs.splice(3, 0, p('next')), (s) => s.replace('</table>\n', '</table>\n<p>next</p>\n')],
  ]
  for (const [name, change, want] of cases) {
    test(name, async () => void expect(await saved(src, change)).toBe(want(src)))
  }

  test('moved, with a cell typed in and a row added in the same save', async () => {
    const page = '<p>a</p>\n<table class="t">\n  <tr><td class="k">x</td><td>y</td></tr>\n</table>\n<p>b</p>\n<p>c</p>\n'
    const out = await saved(page, (bs) => {
      const [t] = bs.splice(1, 1)
      t.rows[0].cells[0].blocks[0].runs[0].text = 'x!'
      t.rows.push({ cells: t.rows[0].cells.map((c: any, x: number) => ({ ...c, blocks: [p('n' + x)] })) })
      bs.push(t)
    })
    expect(out).toBe('<p>a</p>\n<p>b</p>\n<p>c</p>\n<table class="t">\n  <tr><td class="k">x!</td><td>y</td></tr>\n  <tr><td class="k">n0</td><td>n1</td></tr>\n</table>\n')
  })

  test('a large one is read and saved in time', async () => {
    const page = (n: number) => '<table>\n' + Array.from({ length: n }, (_, i) => `<tr><td>${i}</td><td>name ${i}</td><td></td></tr>\n`).join('') + '</table>\n'
    const time = async (n: number) => {
      const src = page(n)
      const t = performance.now()
      const out = await saved(src, (bs) => (cell(bs, 0, 1).blocks[0].runs[0].text += '!'))
      expect(out).toBe(src.replace('name 0', 'name 0!'))
      return performance.now() - t
    }
    const small = await time(625)
    expect(await time(5000)).toBeLessThan(Math.max(small, 100) * 30)
  }, 60_000)
})

describe('random files with random edits', () => {
  test('are read back as the document showed them, unedited parts and hidden ones kept', async () => {
    let said = 0
    for (let n = 1; n <= 450; n++) {
      seed = n * 7919
      const src = file()
      const edits = n > 300 ? 3 : 1
      const blocks = await blocksOf(src)
      expect((await save(src, structuredClone(blocks))).text).toBe(src)
      const edited = structuredClone(blocks)
      const log: string[] = []
      for (let k = 0; k < edits; k++) edit(edited, log)
      const out = await save(src, edited)
      const where = `file ${n}: ${log.join(', ')}\n${JSON.stringify(src)}\n${JSON.stringify(out.text)}`
      const again = await blocksOf(out.text)
      if (out.lost.length) said++
      else expect([where, shown(again)]).toEqual([where, shown(edited)])
      expect((await save(out.text, again)).text).toBe(out.text)
      for (const keep of ['<!-- note -->', '<script>var a = "</p>"</script>', '<input id=n>', '<form action="/s">'])
        expect([where, out.text.split(keep).length]).toEqual([where, src.split(keep).length])
      // an edit of one paragraph's text changes the source inside that paragraph only
      if (edits === 1 && !src.includes('<table') && /^(type|delete|bold|italic|link) /.test(log[0]) && out.text !== src) {
        // (a file that shows nothing has no paragraph to stay inside)
        const [lo, hi] = paragraphSpans(src)[edited[Number(/p(\d+)/.exec(log[0])![1])].pid - 1] ?? [0, src.length]
        let a = 0
        while (a < src.length && src[a] === out.text[a]) a++
        let z = 0
        while (z < src.length - a && z < out.text.length - a && src[src.length - 1 - z] === out.text[out.text.length - 1 - z]) z++
        expect([where, a >= lo - 3 && src.length - z <= hi + 3]).toEqual([where, true])
      }
    }
    // (a code block made a heading has no way to keep its line breaks: all that is said here)
    expect(said).toBeLessThan(25)
  }, 30_000)
})

test('saving takes time in proportion to the file', async () => {
  const time = async (src: string) => {
    const blocks = await blocksOf(src)
    for (const b of blocks) b.runs[0].text = 'Q' + b.runs[0].text
    let best = Infinity
    for (let k = 0; k < 3; k++) {
      const t = performance.now()
      await save(src, blocks)
      best = Math.min(best, performance.now() - t)
    }
    return best
  }
  for (const page of [
    (n: number) => Array.from({ length: n }, (_, i) => `<p>paragraph ${i} <b>b</b></p>\n`).join(''),
    (n: number) => '<ul>\n' + Array.from({ length: n }, (_, i) => `<li>item ${i}</li>\n`).join('') + '</ul>\n',
    (n: number) => '<p>' + Array.from({ length: n * 2 }, (_, i) => `word${i} <i>x</i> `).join('') + '</p>',
  ]) {
    const small = await time(page(1000))
    // (8 times as much: the square of that would be 64)
    expect(await time(page(8000))).toBeLessThan(Math.max(small, 20) * 30)
  }
}, 60_000)

describe('a picture that is changed or moved keeps what else its element says (#1162)', () => {
  const GIF = 'data:image/gif;base64,R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw=='
  const OTHER = 'data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7'
  const SAID = 'title="T" class="c" id="i" data-x="1"'
  const IMG = `<img src="${GIF}" alt="old" ${SAID}>`
  const pictures = (bs: any[]): any[] => bs.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r: any) => r.cells.flatMap((c: any) => pictures(c.blocks))) : b.runs.filter((r: any) => r.t === 'img')))
  /** the save of the editor, which has the bytes of the document's pictures */
  async function changed(src: string, change: Change) {
    const blocks = await blocksOf(src)
    const images = new Map<string, string>(pictures(blocks).map((r) => [r.target, GIF]))
    images.set('other', OTHER)
    change(blocks)
    return saveHtml(src, blocks, (t) => docxBodyHtml([t], images, 'file'), images, (t) => blocksOf(t))
  }
  const alt: Change = (bs) => void Object.assign(pictures(bs).at(-1), { alt: 'new', altSet: true })

  for (const [what, src, change, out] of [
    ['its alternative text', `<p>a ${IMG} b</p>\n`, alt, `<p>a ${IMG.replace('old', 'new')} b</p>\n`],
    ['its alternative text, alone in a box', `<div>${IMG}</div>\n`, alt, `<div>${IMG.replace('old', 'new')}</div>\n`],
    ['its alternative text, in a link in a cell', `<table class="t"><tr><td data-z="3">one <a href="http://a/" class="l">${IMG}</a></td></tr></table>\n`, alt, `<table class="t"><tr><td data-z="3">one <a href="http://a/" class="l">${IMG.replace('old', 'new')}</a></td></tr></table>\n`],
    ['its alternative text, the second of two alike', `<p><img src="${GIF}" alt="old" id="one"> x <img src="${GIF}" alt="old" id="two"/></p>\n`, alt, `<p><img src="${GIF}" alt="old" id="one"> x <img src="${GIF}" alt="new" id="two"/></p>\n`],
    ['its alternative text, where it had none', `<p><img src="${GIF}" title=t></p>\n`, alt, `<p><img src="${GIF}" title=t alt="new"></p>\n`],
    [
      'another picture in its place',
      `<p><img src="${GIF}" alt="old" srcset="${GIF} 2x" sizes="1px" style="width:40px; height:40px; border:1px solid" class=c></p>\n`,
      ((bs) => void Object.assign(pictures(bs)[0], { target: 'other', repl: true, w: 15, h: 15 })) as Change,
      `<p><img src="${OTHER}" alt="old" style="border:1px solid" class=c width="20" height="20"></p>\n`,
    ],
    ['its size along with its text', `<p>a ${IMG}</p>\n`, ((bs) => void Object.assign(pictures(bs)[0], { alt: 'new', w: 3, h: 3 })) as Change, `<p>a <img src="${GIF}" alt="new" ${SAID} width="4" height="4"></p>\n`],
    ['moved to another paragraph', `<p>a ${IMG}</p>\n<p>second</p>\n`, ((bs) => void bs[1].runs.push(bs[0].runs.pop())) as Change, `<p>a </p>\n<p>second${IMG}</p>\n`],
    ['moved to the front of its own', `<p>abcdef ${IMG}</p>\n`, ((bs) => void bs[0].runs.unshift(bs[0].runs.pop())) as Change, `<p>${IMG}abcdef </p>\n`],
    ['moved to a cell', `<p>a ${IMG}</p>\n<table><tr><td>x</td></tr></table>\n`, ((bs) => void bs[1].rows[0].cells[0].blocks[0].runs.push(bs[0].runs.pop())) as Change, `<p>a </p>\n<table><tr><td>x${IMG}</td></tr></table>\n`],
  ] as [string, string, Change, string][]) {
    test(what, async () => {
      expect(await changed(src, change)).toEqual({ text: out, lost: [] })
    })
  }

  test('a copy of it is a picture of its own: the attributes, an id among them, stay with the one', async () => {
    const src = `<p>first</p>\n<p>a ${IMG}</p>\n`
    const { text } = await changed(src, (bs) => void bs[0].runs.push({ ...pictures(bs)[0] }))
    expect(text).toBe(`<p>first<img src="${GIF}" alt="old" width="1" height="1"></p>\n<p>a ${IMG}</p>\n`)
  })

  test('a value without quotes keeps the "/" it ends with', async () => {
    expect((await changed(`<p>a <img src="${GIF}" data-u=a/> b <img src="${GIF}" data-u="b"/></p>\n`, (bs) => void pictures(bs).forEach((p) => Object.assign(p, { alt: 'new', altSet: true })))).text).toBe(
      `<p>a <img src="${GIF}" data-u=a/ alt="new"> b <img src="${GIF}" data-u="b" alt="new"/></p>\n`,
    )
  })

  test('two alike that change places each stay one element', async () => {
    const img = (n: string) => `<img id="${n}" src="${GIF}">`
    const { text, lost } = await changed(`<p>x</p>\n<div>${img('two')} t</div>\n<p>${img('three')}</p>\n`, (bs) => {
      const two = bs[1].runs.shift()
      bs[0].runs.push(two)
      bs[1].runs.unshift(bs[2].runs.pop())
    })
    expect(lost).toEqual([])
    expect(text).toBe(`<p>x${img('two')}</p>\n<div>${img('three')} t</div>\n<p><br></p>\n`)
  })

  test('random moves and deletions among pictures alike write each element once, and drop none without a word', async () => {
    let seed = 11
    const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
    for (let it = 0; it < 300; it++) {
      let n = 0
      const img = () => `<img data-n="${++n}" src="${GIF}"${rnd(4) ? '' : ' alt="a"'}>`
      const words = () => ['one ', 't ', '', ''][rnd(4)]!
      const block = () => [() => `<p>${words()}${img()}</p>`, () => `<div>${img()}${words()}</div>`, () => `<p>${words()}${img()} ${img()}</p>`, () => `<p>x</p>`, () => `<table><tr><td>${img()}</td><td>${words()}${img()}</td></tr></table>`][rnd(5)]!()
      const src = Array.from({ length: 2 + rnd(4) }, block).join('\n') + '\n'
      const ops: string[] = []
      const left: string[] = []
      const { text, lost } = await changed(src, (bs) => {
        const paras = (list: any[]): any[] => list.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r: any) => r.cells.flatMap((c: any) => paras(c.blocks))) : [b]))
        const numbers = [...src.matchAll(/data-n="(\d+)"/g)].map((m) => m[1]!)
        pictures(bs).forEach((p, k) => (p.n = numbers[k]))
        for (let k = 1 + rnd(4); k > 0; k--) {
          const from = paras(bs).flatMap((p) => p.runs.filter((r: any) => r.t === 'img').map((r: any) => [p, r]))
          if (!from.length) break
          const [p, r] = from[rnd(from.length)]!
          p.runs.splice(p.runs.indexOf(r), 1)
          if (!rnd(4)) {
            ops.push(`delete ${r.n}`)
            continue
          }
          const to = paras(bs)
          const at = rnd(to.length)
          const where = rnd(to[at].runs.length + 1)
          to[at].runs.splice(where, 0, r)
          ops.push(`move ${r.n} to ${at}:${where}`)
        }
        left.push(...pictures(bs).map((p) => p.n))
      })
      const written = [...text.matchAll(/data-n="(\d+)"/g)].map((m) => m[1]!)
      const unnamed = left.filter((x) => !written.includes(x) && !lost.some((l) => l.includes(`data-n="${x}"`)))
      expect({ src, ops, twice: written.filter((x, k) => written.indexOf(x) !== k), unnamed }).toEqual({ src, ops, twice: [], unnamed: [] })
    }
  }, 60_000)

  test('one deleted is not asked for; one that can only be written anew is named with what it loses', async () => {
    expect((await changed(`<p>a ${IMG} b</p>\n`, (bs) => void bs[0].runs.splice(1, 1))).lost).toEqual([])
    const table: Change = (bs) => {
      const r = bs[0].runs.pop()
      bs.push({ t: 'tbl', cols: [100], rows: [{ cells: [{ colSpan: 1, rowSpan: 1, blocks: [{ ...bs[1], pid: 999, runs: [r] }] }] }] })
    }
    expect((await changed(`<p>a ${IMG}</p>\n<p>z</p>\n`, table)).lost).toEqual([expect.stringContaining('<img class="c" data-x="1"')])
  })
})

describe('a link on a picture is saved with it (#1193)', () => {
  const PIC = 'data:image/gif;base64,R0lGODdhKAAoAIAAAP8AAAAAACwAAAAAKAAoAAACI4SPqcvtD6OctNqLs968+w+G4kiW5omm6sq27gvH8kzXdl0AADs='
  const pic = `<img src="${PIC}" alt="pic">`
  /** the pictures of the document, by the part the engine gave each: their data: address, for the save */
  const imagesOf = (blocks: any[]) => new Map<string, string>(blocks.flatMap((b: any) => (b.t === 'p' ? b.runs : []).filter((r: any) => r.t === 'img').map((r: any) => [r.target, PIC] as [string, string])))
  const savePics = (src: string, blocks: any[]) => saveHtml(src, blocks, (t) => docxBodyHtml([t]), imagesOf(blocks), (t) => blocksOf(t))
  const imgOf = (bs: any[]) => bs[0].runs.find((r: any) => r.t === 'img')

  test('a file with a linked picture is saved as it is, when nothing is edited', async () => {
    const src = `<p>a <a href="https://old.example/" title="t">${pic}</a> b</p>`
    const blocks = await blocksOf(src)
    expect(imgOf(blocks).href).toBe('https://old.example/')
    const { text, lost } = await savePics(src, blocks)
    expect(lost).toEqual([])
    expect(text).toBe(src)
  })

  test('a link added on a picture stands in <a href> in the file', async () => {
    const src = `<p>a ${pic} b</p>`
    const blocks = await blocksOf(src)
    imgOf(blocks).href = 'https://example.org/'
    const { text, lost } = await savePics(src, blocks)
    expect(lost).toEqual([])
    expect(text).toBe(`<p>a <a href="https://example.org/">${pic}</a> b</p>`)
  })

  test('a link added on a picture in an <a name>, a place without an address', async () => {
    const src = `<p>a <a name="x">${pic}</a> b</p>`
    const blocks = await blocksOf(src)
    imgOf(blocks).href = 'https://example.org/'
    const { text, lost } = await savePics(src, blocks)
    expect(lost).toEqual([])
    expect(text).toBe(`<p>a <a name="x"><a href="https://example.org/">${pic}</a></a> b</p>`)
  })

  test('the address of a picture link is changed where it stands', async () => {
    const src = `<p>a <a href="https://old.example/" title="t">${pic}</a> b</p>`
    const blocks = await blocksOf(src)
    imgOf(blocks).href = 'https://new.example/'
    const { text, lost } = await savePics(src, blocks)
    expect(lost).toEqual([])
    expect(text).toBe(`<p>a <a href="https://new.example/" title="t">${pic}</a> b</p>`)
  })

  test('a link taken off a picture leaves the picture', async () => {
    const src = `<p>a <a href="https://old.example/">${pic}</a> b</p>`
    const blocks = await blocksOf(src)
    const r = imgOf(blocks)
    delete r.href
    delete r.lk
    const { text, lost } = await savePics(src, blocks)
    expect(lost).toEqual([])
    expect(text).toBe(`<p>a ${pic} b</p>`)
  })

  test('a link changed on a picture beside text typed in the same paragraph', async () => {
    const src = `<p>a <a href="https://old.example/">${pic}</a> b</p>`
    const blocks = await blocksOf(src)
    imgOf(blocks).href = 'https://new.example/'
    const p = blocks[0]
    const last = p.runs[p.runs.length - 1]
    p.runs[p.runs.length - 1] = { ...last, text: last.text + '!' }
    const { text, lost } = await savePics(src, blocks)
    expect(lost).toEqual([])
    expect(text).toBe(`<p>a <a href="https://new.example/">${pic}</a> b!</p>`)
  })

  test('a link a document may not keep is not written, and is named', async () => {
    for (const href of ['javascript:alert(1)', 'data:text/html,<script>alert(1)</script>']) {
      const src = `<p>a ${pic} b</p>`
      const blocks = await blocksOf(src)
      imgOf(blocks).href = href
      const { text, lost } = await savePics(src, blocks)
      expect(text).toBe(src)
      expect(lost).toHaveLength(1)
    }
  })
})
