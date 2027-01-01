/**
 * HTML pages edited by the real editor, at random, and saved: what the document shows is what the file then reads as,
 * and nothing of the file that the document does not show goes, unless the save says so. The paragraphs other tests
 * build by hand are not shaped as the editor makes them (see html-save.test.ts).
 */
import { expect, test } from 'bun:test'
import { saveHtml } from '../src/core/htmlcheck'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { docxBodyHtml, pictureData } from '../src/react/file/text'

async function open(src: string) {
  const client = await DocumentClient.open(new File([src], 'a.html'), { worker: false })
  const st: any = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b: any) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  const editor = new DocxEditor(client, st, () => {}) as any
  const d = { client, st, editor, base: (await client.call('plain.source')) as string, sel: null as any }
  editor.input.sel = () => d.sel
  editor.input.restore = (s: any) => void (d.sel = s)
  return d
}
type Doc = Awaited<ReturnType<typeof open>>

async function flush(d: Doc) {
  for (let i = 0; i < 2000 && d.editor.busy; i++) await new Promise((r) => setTimeout(r, 1))
}

const textOf = (p: any): string => p.runs.map((r: any) => (r.tc?.k === 'del' ? '' : (r.text ?? ''))).join('')

function paragraphs(blocks: any[], pre = '', cell = ''): { pa: string; text: string; cell: string }[] {
  return blocks.flatMap((b, i) => {
    if (b.t === 'p') return [{ pa: pre + i, text: textOf(b), cell }]
    if (b.t !== 'tbl') return []
    return b.rows.flatMap((r: any, y: number) => r.cells.flatMap((c: any, x: number) => paragraphs(c.blocks, `${pre}${i}.${y}.${x}.`, `${pre}${i}`)))
  })
}

// ---------------------------------------------------------------- pages and edits

let seed = 1
const rnd = (n: number) => { seed = (seed * 16807) % 2147483647; return seed % n }
const pick = <T>(a: T[]) => a[rnd(a.length)]

let made = 0
const word = () => pick(['alpha', 'beta', 'gamma', 'delta', 'eps', 'x']) + ++made
/** what the document does not show, or shows as more than text: marked, to be looked for in the file */
let kept: string[] = []
function keep(inCell: boolean): string {
  const k = `${inCell ? 'CELL' : 'KEEP'}${++made}`
  const item = pick([`<!--${k}-->`, `<script>var ${k}=1</script>`, `<div hidden>${k}</div>`, `<span style="display:none">${k}</span>`, `<input name=${k}>`, `<div id=${k}></div>`, `<select name=${k}><option>o</option></select>`])
  kept.push(k)
  return item
}
const maybeKeep = (inCell: boolean) => (rnd(5) === 0 ? keep(inCell) : '')
/** line breaks that end a block, and one */
const tail = () => (rnd(6) === 0 ? pick(['<br>', '<br><br>']) : '')
const inline = (inCell: boolean): string =>
  Array.from({ length: 1 + rnd(3) }, () => {
    const w = word()
    return pick([w, w, `<b>${w}</b>`, `<a href="/${w}" class="c" target=t>${w}</a>`, `<span class="s" data-k="1">${w}</span>`, `<a title=" href=z" href="/${w}">${w}</a>`, `${w}${maybeKeep(inCell)}`])
  }).join(' ') + tail()
const list = (depth: number, inCell: boolean): string => {
  const tag = pick(['ul', 'ol'])
  const items = Array.from({ length: 1 + rnd(3) }, () => {
    const nested = depth < 2 && rnd(3) === 0 ? '\n ' + list(depth + 1, inCell) : ''
    const own = rnd(5) === 0 ? `<p>${inline(inCell)}</p>` : inline(inCell)
    const more = rnd(6) === 0 ? pick([`<p>${word()}</p>`, `<pre>${word()}</pre>`, `<blockquote>${word()}</blockquote>`, `<table><tr><td>${word()}</td></tr></table>`, `<div>${word()}</div>`]) : ''
    if (rnd(12) === 0) return '<li><br></li>'
    return `<li${rnd(4) === 0 ? ' class="li"' : ''}>${maybeKeep(inCell)}${own}${more}${nested}${maybeKeep(inCell)}</li>`
  })
  return `<${tag}${rnd(4) === 0 ? ' class="list"' : ''}>\n ${items.join(`\n ${maybeKeep(inCell)}`)}\n</${tag}>`
}
const table = (): string => {
  const cols = 1 + rnd(3)
  const cell = (tag: string) => {
    const inner = pick([inline(true), inline(true), `<p>${inline(true)}</p><p>${word()}</p>`, list(1, true), `${word()}<table><tr><td>${word()}</td><td>${word()}</td></tr></table>`, '', '<br>', `<p>${word()}</p><p><br></p><p>${word()}</p>`])
    return `<${tag}${rnd(4) === 0 ? ' class="td"' : ''}>${maybeKeep(true)}${inner}</${tag}>`
  }
  const row = (tag: string) => `<tr${rnd(4) === 0 ? ' class="tr"' : ''}>${Array.from({ length: cols }, () => cell(tag)).join('')}</tr>`
  const body = Array.from({ length: 1 + rnd(3) }, () => row('td')).join('\n')
  return `<table class="t">\n${rnd(3) === 0 ? `<thead>\n${row('th')}\n</thead>\n<tbody>\n${body}\n</tbody>` : body}\n</table>`
}
const block = (): string =>
  pick([
    () => `<p>${inline(false)}</p>`,
    () => '<p><br></p>',
    () => `<div>${inline(false)}<br></div>\n<div><br></div>`,
    () => `<p class="p" id="p${++made}">${inline(false)}</p>`,
    () => `<h2>${inline(false)}</h2>`,
    () => list(0, false),
    () => list(0, false),
    () => table(),
    () => `<div class="box">\n <p>${inline(false)}</p>\n</div>`,
    () => `<form><label for=a>${word()}</label> <input id=a></form>`,
    () => `<pre>${word()}\n${word()}</pre>`,
    () => keep(false),
  ])()

const OPS = ['type', 'type', 'type', 'enter', 'break', 'break', 'clear', 'enter', 'delete', 'backspace', 'list', 'list', 'indent', 'heading', 'bold', 'link', 'paste', 'rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'merge', 'unmerge', 'undo', 'redo']

function edit(d: Doc, done: string[]) {
  const ps = paragraphs(d.st.blocks)
  if (!ps.length) return
  const op = pick(OPS)
  const inTable = ps.filter((p) => p.cell)
  const p = /^(row|col|del[RC]|merge|unmerge)/.test(op) && inTable.length ? pick(inTable) : pick(ps)
  // (the two ends of a paragraph are where the edits differ most)
  const o = rnd(3) === 0 ? pick([0, p.text.length]) : rnd(p.text.length + 1)
  const caret = { a: { pa: p.pa, o }, f: { pa: p.pa, o } }
  const span = () => {
    const q = ps[Math.min(ps.length - 1, ps.indexOf(p) + rnd(3))]
    // (the editor selects over the paragraphs of one box only)
    const to = q.cell === p.cell && q.pa.split('.').slice(0, -1).join() === p.pa.split('.').slice(0, -1).join() ? q : p
    return { a: { pa: p.pa, o }, f: { pa: to.pa, o: to === p ? o + rnd(p.text.length - o + 1) : rnd(to.text.length + 1) } }
  }
  const e = d.editor
  d.sel = caret
  done.push(`${op}@${p.pa}:${o}`)
  if (op === 'type') opInsert(e, d.sel, pick(['Z', ' and ', '<i>&', ' ']))
  else if (op === 'enter') opEnter(e, d.sel)
  else if (op === 'break') opInsert(e, d.sel, '\n', { label: 'linebreak' })
  else if (op === 'clear') { if (p.text) opDelete(e, (d.sel = { a: { pa: p.pa, o: 0 }, f: { pa: p.pa, o: p.text.length } })) }
  else if (op === 'delete') opDelete(e, (d.sel = span()))
  else if (op === 'backspace') opBackspace(e, d.sel)
  else if (op === 'list') e.setList(pick(['bullet', 'number', null]))
  else if (op === 'indent') e.indent(pick([1, -1]))
  else if (op === 'heading') e.setPara({ style: pick(['Heading2', 'Normal']) })
  else if (op === 'bold') { d.sel = span(); e.format({ b: true }, { b: true }) }
  else if (op === 'link') { d.sel = span(); void e.setLink(pick(['https://e.example/n', null]), d.sel)?.catch?.(() => {}) }
  else if (op === 'paste') {
    const html = pick(['<p>one</p><p>two</p>', '<ul><li>pasted</li></ul>', '<b>w</b>', '<table><tr><td>t</td></tr></table>'])
    e.pasteRich(d.sel, { getData: (t: string) => (t === 'text/html' ? html : 'w'), types: ['text/html', 'text/plain'], files: [], items: [] } as any)
  } else if (op === 'merge') { d.sel = span(); const q = inTable.find((x) => x.cell === p.cell && x.pa !== p.pa); if (q) d.sel = { a: caret.a, f: { pa: q.pa, o: 0 } }; e.mergeCells() }
  else if (op === 'unmerge') e.unmergeCell()
  else if (op === 'undo') e.undo()
  else if (op === 'redo') e.redo()
  else e.tableOp(op)
}

/** the text of a document, spaces aside (a file shows them as a browser does) */
const said = (blocks: any[]) => paragraphs(blocks).map((p) => p.text.replace(/\s+/g, '')).join('')

/** the lines of the paragraphs outside tables, empty ones too; a file that shows nothing opens as one empty one */
const lines = (blocks: any[]): string[] => {
  const all = blocks.filter((b) => b.t === 'p').map((b) => textOf(b).replace(/[^\S\n]+/g, ''))
  return all.length === 1 && !all[0] ? [] : all
}

/** the items of lists that have a text: the level, the number or bullet, the text (a list with an attribute may number itself otherwise) */
const items = (blocks: any[]): string[] =>
  blocks.flatMap((b) => {
    if (b.t === 'tbl') return b.rows.flatMap((r: any) => r.cells.flatMap((c: any) => items(c.blocks)))
    const text = b.t === 'p' && b.lst ? textOf(b).replace(/\s+/g, '') : ''
    return text ? [`${b.ilvl ?? 0} ${b.lst === 'number' ? b.marker?.text : '*'} ${text}`] : []
  })

/** a page's own look: no edit may write it at a paragraph or a cell */
const BODY = '<html><head><title>t</title></head>\n<body style="font-family:Georgia;color:#333333;font-size:12pt;background:#eeeeee">\n'

/**
 * Empty lines are compared on pages with nothing the document does not show and no table (the editor puts an empty
 * paragraph between two tables), and no item with blocks of its own (a paragraph, a quote, a list): a new or emptied
 * line there may be written beside the block, not at it.
 */
const oddBoxes = (src: string) => /<li\b[^>]*>(?:(?!<\/li>)[^])*?<(?:p|pre|blockquote|div|ul|ol)\b/.test(src)

/**
 * Whether the file has the lines of the document. Two shapes make another number of empty ones: an item left with only
 * its nested list is an empty item, and a form field or a label whose words are all deleted takes no line of the reader.
 */
function sameLines(doc: string[], read: string[], out: string) {
  const full = (x: string[]) => JSON.stringify(x.filter(Boolean))
  const more = /<li\b[^>]*>\s*<(?:ul|ol)\b/.test(out)
  const fewer = /<(option|label)\b[^>]*>(?:\s|&nbsp;)*<\/\1>/.test(out)
  if (JSON.stringify(doc) === JSON.stringify(read)) return true
  return full(doc) === full(read) && ((more && read.length > doc.length) || (fewer && read.length < doc.length))
}

test('random edits by the editor: the file reads as the document, and what is not shown stays', async () => {
  const from = Number(process.env.HTML_SEED ?? 1)
  const count = Number(process.env.HTML_SEEDS ?? 1500)
  const until = Date.now() + (process.env.HTML_SEEDS ? Infinity : 20_000)
  const failed: string[] = []
  let ran = 0
  let told = 0
  for (let n = from; n < from + count && Date.now() < until && failed.length < 8; n++, ran++) {
    seed = n * 7919 + 13
    made = 0
    kept = []
    const page = Array.from({ length: 2 + rnd(4) }, block).join('\n') + '\n'
    const src = n % 3 ? page : BODY + page + '</body></html>\n'
    const done: string[] = []
    const fail = (why: string, out = '') => failed.push(`seed ${n}: ${why}\n  ${JSON.stringify(src)}\n  ${done.join(' ')}\n  ${JSON.stringify(out)}`)
    let d: Doc | undefined
    try {
      d = await open(src)
      const save = async () => {
        await flush(d!)
        const images = await pictureData(d!.st.blocks, (t) => d!.client.call('part', t) as Promise<Blob>)
        return saveHtml(d!.base, d!.st.blocks, (t) => docxBodyHtml([t], images, 'file'), images, (text) => d!.client.call('text.reread', text, 'a.html') as Promise<any>)
      }
      if (n % 10 === 0 && (await save()).text !== d.base) fail('an unedited file changed')
      for (let k = 1 + rnd(4); k > 0; k--) {
        edit(d, done)
        await flush(d)
      }
      const out = await save()
      if (out.lost.length) told++
      else {
        const again = (await d.client.call('text.reread', out.text, 'a.html')) as any[]
        if (said(again) !== said(d.st.blocks)) fail(`text: ${said(d.st.blocks)} read as ${said(again)}`, out.text)
        else if (!kept.length && !src.includes('<table') && !oddBoxes(src) && !sameLines(lines(d.st.blocks), lines(again), out.text)) fail(`lines: ${JSON.stringify(lines(d.st.blocks))} read as ${JSON.stringify(lines(again))}`, out.text)
        else if (JSON.stringify(items(again)) !== JSON.stringify(items(d.st.blocks))) fail(`lists: ${JSON.stringify(items(d.st.blocks))} read as ${JSON.stringify(items(again))}`, out.text)
        else if (/Georgia|#333|#eee|12pt|16px/.test(out.text.replace(BODY, ''))) fail('the look of the page written again', out.text)
        const cut = done.some((x) => /^(delRow|delCol|delete)/.test(x))
        const gone = kept.filter((k) => new RegExp(`${k}(?!\\d)`).test(src) && !new RegExp(`${k}(?!\\d)`).test(out.text) && !(cut && k.startsWith('CELL')))
        if (gone.length) fail(`gone: ${gone.join(' ')}`, out.text)
      }
    } catch (e: any) {
      fail(`threw ${e.stack?.split('\n').slice(0, 5).join(' | ')}`)
    } finally {
      d?.client.destroy()
    }
  }
  if (process.env.HTML_SEEDS) console.log(`${ran} seeds, ${told} with something said`)
  expect(failed).toEqual([])
  if (!process.env.HTML_SEEDS) expect(ran).toBeGreaterThan(20)
}, 3_600_000)

test('empty lines and closing line breaks are written so that a browser, and the next opening, show them', async () => {
  const at = (pa: string, o: number, to = o) => ({ a: { pa, o }, f: { pa, o: to } })
  const type = (pa: string, o: number, t: string) => (d: Doc) => opInsert(d.editor, (d.sel = at(pa, o)), t)
  const brk = (pa: string, o: number) => (d: Doc) => opInsert(d.editor, (d.sel = at(pa, o)), '\n', { label: 'linebreak' })
  const cases: [string, (d: Doc) => void, string][] = [
    // (what is not changed stays as the author wrote it)
    ['<p>text<br></p>\n<p>other</p>\n', type('1', 5, '!'), '<p>text<br></p>\n<p>other!</p>\n'],
    ['<p>text<br></p>\n', type('0', 4, '!'), '<p>text!<br></p>\n'],
    // (a line break at the end needs a second one to be seen)
    ['<p>text</p>\n', brk('0', 4), '<p>text<br><br></p>\n'],
    ['<p>text<br></p>\n', brk('0', 4), '<p>text<br><br></p>\n'],
    ['<pre>code\n</pre>\n', brk('0', 4), '<pre>code\n\n</pre>\n'],
    ['<p>one</p>\n', (d) => opEnter(d.editor, (d.sel = at('0', 3))), '<p>one</p>\n<p><br></p>\n'],
    ['<p>one</p>\n<p><br></p>\n<p>two</p>\n', type('1', 0, 'mid'), '<p>one</p>\n<p>mid<br></p>\n<p>two</p>\n'],
    ['<ul>\n<li><br></li>\n<li>two</li>\n</ul>\n', type('0', 0, 'first'), '<ul>\n<li>first<br></li>\n<li>two</li>\n</ul>\n'],
    ['<p>one</p>\n<p><br></p>\n<p>two</p>\n', (d) => opBackspace(d.editor, (d.sel = at('1', 0))), '<p>one</p>\n<p>two</p>\n'],
    // (all of a paragraph's text deleted: it stays a line, with the tags left in it)
    ['<p>one</p>\n<p>two</p>\n', (d) => opDelete(d.editor, (d.sel = at('1', 0, 3))), '<p>one</p>\n<p><br></p>\n'],
    ['<p>one</p>\n<p><a href="/a">two</a></p>\n', (d) => opDelete(d.editor, (d.sel = at('1', 0, 3))), '<p>one</p>\n<p><br></p>\n'],
    ['<ul>\n<li>one\n<ul>\n<li>two</li>\n</ul></li>\n</ul>\n', (d) => opDelete(d.editor, (d.sel = at('0', 0, 3))), '<ul>\n<li><br>\n<ul>\n<li>two</li>\n</ul></li>\n</ul>\n'],
    // (a line made by a `<br>` alone stands where the `<br>` does)
    ['<h1>T</h1>\n<br>\n<p>two</p>\n', type('1', 0, 'X'), '<h1>T</h1>\nX<br>\n<p>two</p>\n'],
    ['<div class=b>\n<hr>\n<br>\n<p>b</p>\n</div>\n', type('0', 0, 'X'), '<div class=b>\n<hr>\nX<br>\n<p>b</p>\n</div>\n'],
    ['<body>\n<br>\n</body>\n', type('0', 0, 'X'), '<body>\nX<br>\n</body>\n'],
    ['<p>one</p>\n<br>\n<p>two</p>\n', (d) => opEnter(d.editor, (d.sel = at('1', 0))), '<p>one</p>\n<br>\n<p><br></p>\n<p>two</p>\n'],
    ['<p>one</p>\n<br>\n<p>two</p>\n', (d) => opBackspace(d.editor, (d.sel = at('1', 0))), '<p>one</p>\n<p>two</p>\n'],
    // (the closing `<br>` of text that is no element of its own is not written twice)
    ['<table>\n<tr><td>a b<br><br></td></tr>\n</table>\n', type('0.0.0.0', 0, 'X'), '<table>\n<tr><td>Xa b<br><br></td></tr>\n</table>\n'],
    ['a b<br><br>\n<p>c</p>\n', type('0', 0, 'X'), 'Xa b<br><br>\n<p>c</p>\n'],
    ['<table>\n<tr><td>a<br></td></tr>\n</table>\n', (d) => opEnter(d.editor, (d.sel = at('0.0.0.0', 1))), '<table>\n<tr><td>a<br><p><br></p></td></tr>\n</table>\n'],
    // (a new item after the text of one that holds a block: between the two, the block going to the new item)
    ['<ul>\n<li>aa<blockquote>q</blockquote></li>\n</ul>\n', (d) => opEnter(d.editor, (d.sel = at('0', 2))), '<ul>\n<li>aa</li>\n<li><br><blockquote>q</blockquote></li>\n</ul>\n'],
    // (an item of a list in a list that becomes a paragraph opens its own list only)
    ['<ul>\n<li>aa\n<ul>\n<li>bb</li>\n<li>cc</li>\n</ul></li>\n</ul>\n', (d) => opBackspace(d.editor, (d.sel = at('1', 0))), '<ul>\n<li>aa\n\n<p style="margin-left:36pt">bb</p>\n<ul>\n<li>cc</li>\n</ul></li>\n</ul>\n'],
    // (a cleared quote is still a line)
    ['<blockquote>q</blockquote>\n<p>two</p>\n', (d) => opDelete(d.editor, (d.sel = at('0', 0, 1))), '<blockquote><br></blockquote>\n<p>two</p>\n'],
    // (an empty line in elements of its own, as word processors write them: typed text goes before the `<br>`, in them)
    ['<div><font face=Arial><br></font></div>\n<p>b</p>\n', type('0', 0, 'Q'), '<div><font face=Arial>Q<br></font></div>\n<p>b</p>\n'],
    ['<p class=MsoNormal><span lang=EN-US><br></span></p>\n<p>b</p>\n', type('0', 0, 'Q'), '<p class=MsoNormal><span lang=EN-US>Q<br></span></p>\n<p>b</p>\n'],
    ['<p><b><i><br></i></b></p>\n<p>b</p>\n', type('0', 0, 'Q'), '<p><b><i>Q<br></i></b></p>\n<p>b</p>\n'],
    ['<p><span><br></span></p>\n<p>b</p>\n', (d) => opBackspace(d.editor, (d.sel = at('1', 0))), '<p>b</p>\n'],
    ['<p>a</p>\n<span><br></span>\n<p>b</p>\n', type('1', 0, 'Q'), '<p>a</p>\n<span>Q<br></span>\n<p>b</p>\n'],
    ['<table>\n<tr><td><font face=Arial><br></font></td></tr>\n</table>\n', type('0.0.0.0', 0, 'Q'), '<table>\n<tr><td><font face=Arial>Q<br></font></td></tr>\n</table>\n'],
  ]
  for (const [src, change, want] of cases) {
    const d = await open(src)
    change(d)
    await flush(d)
    const images = await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>)
    const out = await saveHtml(d.base, d.st.blocks, (t) => docxBodyHtml([t], images, 'file'), images, (text) => d.client.call('text.reread', text, 'a.html') as Promise<any>)
    expect([src, out.text, out.lost]).toEqual([src, want, []])
    const again = (await d.client.call('text.reread', out.text, 'a.html')) as any[]
    expect([src, lines(again)]).toEqual([src, lines(d.st.blocks)])
    d.client.destroy()
  }
})

/** pages of any shape: bare line breaks and text between blocks, items and cells with blocks of their own */
function anyPage(): string {
  const inl = () => pick([word(), `${word()} ${word()}`, `<b>${word()}</b> ${word()}`, `<a href="/x" target=_blank>${word()}</a>`, `${word()}<br>`, `${word()}<br>${word()}`, `${word()}<br><br>`, `<i>${word()}<br></i>`, `${word()} <!--c-->`, `<span class=s data-a=1>${word()}</span>`])
  const any = (depth: number): string =>
    pick([
      () => `<p>${inl()}</p>`,
      () => '<p><br></p>',
      () => '<br>',
      () => '<br/>',
      () => pick(['<p><span><br></span></p>', '<p class=MsoNormal><span lang=EN-US><br></span></p>', '<div><font face=Arial><br></font></div>', '<p><b><i><br></i></b></p>', '<span><br></span>']),
      () => `${word()}<br>\n${word()}`,
      () => inl(),
      () => `<div>${inl()}</div>`,
      () => (depth < 2 ? `<div class=d>\n${any(depth + 1)}\n${any(depth + 1)}\n${any(depth + 1)}\n</div>` : `<div>${word()}</div>`),
      () => `<ul>\n<li>${inl()}</li>\n<li><p>${inl()}</p></li>\n</ul>`,
      () => `<ul>\n<li>${inl()}\n<ul>\n<li>${inl()}</li>\n<li>${word()}</li>\n</ul></li>\n<li>${inl()}<blockquote>${word()}</blockquote></li>\n</ul>`,
      () => `<ol>\n<li>${word()}<p>${inl()}</p></li>\n<li><p>${word()}</p><p>${inl()}</p></li>\n</ol>`,
      () => `<table>\n<tr><td>${inl()}</td><td><br></td></tr>\n<tr><td><p>${word()}</p><br><p>${word()}</p></td><td>${inl()}</td></tr>\n</table>`,
      () => `<h2>${inl()}</h2>`,
      () => `<pre>${word()}\n${word()}\n</pre>`,
      () => `<blockquote>${inl()}</blockquote>`,
      () => '<script>s()</script>',
      () => '<!-- n -->',
      () => '<hr>',
    ])()
  const body = Array.from({ length: 2 + rnd(5) }, () => any(0)).join('\n') + '\n'
  return rnd(2) ? body : `<!doctype html>\n<html><body>\n${body}</body></html>\n`
}

/**
 * The paragraphs of a document as its file can say them: a cell's are its lines, spaces aside, and the thin empty one
 * the layout keeps between two tables is none. A file that shows nothing opens as one empty paragraph.
 */
function shape(blocks: any[]): string {
  const flat = (bs: any[]): string[] => bs.flatMap((b) => (b.t === 'p' ? [textOf(b).replace(/[^\S\n]+/g, '')] : b.rows.flatMap((r: any) => r.cells.flatMap((c: any) => flat(c.blocks)))))
  const out: unknown[] = blocks.flatMap((b): unknown[] => {
    if (b.t !== 'p') return [b.rows.map((r: any) => r.cells.map((c: any) => flat(c.blocks).join('\n')))]
    return b.ps.line === 6 && !textOf(b) ? [] : [textOf(b).replace(/[^\S\n]+/g, '')]
  })
  return JSON.stringify(out.length === 1 && out[0] === '' ? [] : out)
}

/** pages with links and looks that hold blocks, and text beside those in them and after them on the same line */
function mixedPage(): string {
  const inl = () => pick([word(), `${word()} ${word()}`, `<i>${word()}</i>`, `${word()}<br>${word()}`, `${word()} <!--c-->`, `<br>${word()}`])
  const box = () => pick([`<div>${inl()}</div>`, `<p>${inl()}</p>`, `<ul>\n<li>${inl()}</li>\n</ul>`, `<h2>${word()}</h2>`, '<hr>'])
  const held = (depth = 0): string => {
    const [open, close] = pick([['<a href="/x" id=a>', '</a>'], ['<b>', '</b>'], ['<span class=s>', '</span>'], ['<font color=red>', '</font>']])
    const parts = Array.from({ length: 2 + rnd(2) }, () => pick([inl, box, box, () => (depth ? word() : held(1))])())
    return open + parts.join(pick(['', '', ' ', '\n'])) + pick(['', '', '<br>']) + close
  }
  const line = () => pick([() => held(), () => `${inl()} ${held()}`, () => `${held()} ${inl()}`, () => `${inl()} ${held()}${inl()}`, () => `${held()}<br>${inl()}`, () => `${held()}${held()}`])()
  return Array.from({ length: 1 + rnd(3) }, () => pick([line, line, () => `<div>${line()}</div>`, () => `<ul>\n<li>${line()}</li>\n<li>${word()}</li>\n</ul>`, () => `<p>${word()}</p>`])()).join('\n') + '\n'
}

/** pages with tables whose tags are out of place: text between the cells, cells in no row, forms around rows, ends left out, and ends that end nothing */
function loosePage(): string {
  const inl = () => pick([word(), word(), `<b>${word()}</b> ${word()}`, `${word()}</br>${word()}`, `${word()}</p>${word()}`, `<i>${word()}</i></div>`, `${word()} <!--c-->`])
  const end = (tag: string) => (rnd(3) ? `</${tag}>` : '')
  const between = () => (rnd(3) ? '' : pick([word(), ` ${word()} `, `<b>${word()}</b>`, `<p>${word()}</p>`, `<font color=red>${word()}`, '</div>', '<form>', '</form>', '<!--c-->']))
  const grid = (): string => {
    const cols = 1 + rnd(3)
    const cell = () => `<td>${pick([inl, inl, () => `<p>${inl()}</p>`])()}${end('td')}`
    const row = () => `${rnd(4) ? '<tr>' : pick(['', '<tbody>', '<tbody><tr>'])}${Array.from({ length: cols }, () => between() + cell()).join('')}${between()}</tr>`
    return `<table>${Array.from({ length: 1 + rnd(3) }, () => between() + row()).join(pick(['', '\n']))}${between()}${rnd(5) ? '</table>' : ''}`
  }
  return Array.from({ length: 2 + rnd(3) }, () => pick([grid, grid, () => `<p>${inl()}</p>`, () => `<div>${inl()}${grid()}</div>`, () => `${word()} ${grid()}`])()).join(pick(['', '\n'])) + '\n'
}

for (const [name, page, some] of [
  ['any page', anyPage, 1500],
  ['a page whose links and looks hold blocks', mixedPage, 400],
  ['a page whose tables have tags out of place', loosePage, 400],
] as const) test(`one edit of ${name}: the file reads as the document, empty lines too, or the save says what does not`, async () => {
  const from = Number(process.env.HTML_SEED ?? 1)
  const count = Number(process.env.HTML_SEEDS ?? some)
  const until = Date.now() + (process.env.HTML_SEEDS ? Infinity : 20_000)
  const failed: string[] = []
  let ran = 0
  let told = 0
  /** saves that named an empty line and nothing else */
  let lines = 0
  for (let n = from; n < from + count && Date.now() < until && failed.length < Number(process.env.HTML_FAILS ?? 8); n++, ran++) {
    seed = n * 7919 + 3
    made = 0
    const src = page()
    const done: string[] = []
    let d: Doc | undefined
    try {
      d = await open(src)
      edit(d, done)
      await flush(d)
      const images = await pictureData(d.st.blocks, (t) => d!.client.call('part', t) as Promise<Blob>)
      const out = await saveHtml(d.base, d.st.blocks, (t) => docxBodyHtml([t], images, 'file'), images, (text) => d!.client.call('text.reread', text, 'a.html') as Promise<any>)
      if (out.lost.join() === '¶') lines++
      if (out.lost.length) told++
      else {
        const [want, got] = [shape(d.st.blocks), shape((await d.client.call('text.reread', out.text, 'a.html')) as any[])]
        if (want !== got) failed.push(`seed ${n} ${done.join(' ')}\n  ${JSON.stringify(src)}\n  ${JSON.stringify(out.text)}\n  doc  ${want}\n  read ${got}`)
      }
    } catch (e: any) {
      failed.push(`seed ${n}: threw ${e.stack?.split('\n').slice(0, 5).join(' | ')}\n  ${JSON.stringify(src)}`)
    } finally {
      d?.client.destroy()
    }
  }
  if (process.env.HTML_SEEDS) console.log(`${ran} seeds, ${told} with something said, ${lines} of them an empty line only`)
  expect(failed).toEqual([])
  // (an empty line that cannot be written where it stands is named, and that is rare)
  expect(lines).toBeLessThanOrEqual(Math.ceil(ran / 200))
  if (!process.env.HTML_SEEDS) expect(ran).toBeGreaterThan(20)
}, 3_600_000)
