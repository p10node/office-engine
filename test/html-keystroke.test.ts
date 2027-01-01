/**
 * One character typed or taken away anywhere in a page changes the source there and nowhere else: the file saved is the
 * one opened with that character put in (or as the escape it needs), or with it gone, byte for byte. Whatever the reader
 * makes of the page, a save must not write again what the edit did not touch.
 */
import { expect, test } from 'bun:test'
import { saveHtml } from '../src/core/htmlcheck'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opDelete, opInsert } from '../src/react/edit/input'
import { docxBodyHtml, pictureData } from '../src/react/file/text'

const PAGES: Record<string, string> = {
  contact: `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><title>t</title><style>.a{color:#333}</style></head>
<body class="page" data-v='2'>
<!-- header -->
<h1 id=top class="t" data-k="1">Our office</h1>
<p class="a" data-x=1>Tel: 1<br>
<a href="/x" target="_blank" rel="nofollow" data-id="7">Write to us</a><br>
<span class="a" style="color:red" data-n='3'>Open daily</span><br>
<b class="s">bold</b> and <i data-i=2>slanted</i> <font face="Arial" size=2 color='#112233'>old</font></p>
<div class='box' data-z="9">first<br/>
<em class=k>second</em> third &amp; more<!-- note --> end<br>
</div>
</body></html>
`,
  lists: `<ul class="nav" data-r="1">
  <li class="i" data-n=1><a href='/a' title="A b">Alpha</a></li>
  <li class="i"><span style="font-weight:bold" data-q="x">Beta</span> gamma<br>
    <a href=/d rel=next>delta</a>
    <ul data-s="2"><li class=c>epsilon</li></ul></li>
</ul>
<ol start="3" class="o"><li data-a>zeta<p class="in">eta</p></li></ol>
`,
  table: `<table class="t" data-t="1">
  <tr class="r"><td class="c" data-c=1>one<br>
    <span class="x" lang="en">two</span></td><th scope='col'><b data-b="1">three</b></th></tr>
  <tr><td style="color:blue">four <!-- c --> five</td><td><p class="p1">six</p>
<p class="p2" data-p="2">seven</p></td></tr>
</table>
<blockquote cite="/q" class="q">eight<br><span class="y">nine</span></blockquote>
`,
  lines: `<p>a<br>\r\n<span style="color:red" class=k>red</span></p>\r\n<p>a<br> &nbsp; b</p>\r\n<pre class="code" data-l="js">x = 1\r\n<span class="kw">let</span> y\r\n</pre>\r\n<div class="d">  spaced   <u data-u>words</u>  here  </div>\r\n<br>\r\n<p><br></p>\r\n<p class=MsoNormal><span lang=EN-US><br></span></p>\r\ntext in the <b class="bb">body</b> itself\r\n`,
}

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

const textOf = (p: any): string => p.runs.map((r: any) => r.text ?? '').join('')
function paragraphs(blocks: any[], pre = ''): { pa: string; text: string }[] {
  return blocks.flatMap((b, i) => (b.t === 'p' ? [{ pa: pre + i, text: textOf(b) }] : b.rows.flatMap((r: any, y: number) => r.cells.flatMap((c: any, x: number) => paragraphs(c.blocks, `${pre}${i}.${y}.${x}.`)))))
}

/** whether `now`, put into the source, is the character typed */
const isTyped = (c: string, now: string) => ({ ' ': /^( |&nbsp;)$/, '&': /^&amp;$/, '<': /^&lt;$/, '>': /^&gt;$/ }[c]?.test(now) ?? now === c)
/** whether `was`, taken from the source, is the character gone: a `<br>` with the white space after it, which would show without it */
const isGone = (c: string, was: string) =>
  c === '\n' ? /^(<br\s*\/?>\s*|\r?\n)$/i.test(was) : /^[ \u00a0]$/.test(c) ? /^(\s+|&nbsp;)$/.test(was) : was === c || was === { '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]

/** what `b` has in place of what of `a`: the one stretch that differs */
function change(a: string, b: string): { at: number; was: string; now: string } {
  let i = 0
  while (i < a.length && a[i] === b[i]) i++
  let z = 0
  while (z < a.length - i && z < b.length - i && a[a.length - 1 - z] === b[b.length - 1 - z]) z++
  return { at: i, was: a.slice(i, a.length - z), now: b.slice(i, b.length - z) }
}

/** whether `out` is `src` with the keystroke made, and nothing else */
function exact(src: string, out: string, typed: string | null, gone: string | null): boolean {
  const c = change(src, out)
  if (typed !== null) return !c.was && isTyped(typed, c.now)
  if (c.now) return false
  // (the stretch gone can be told several ways where it ends as what follows begins: `<br><span` less `br><`)
  for (let k = c.at; k >= 0 && k >= c.at - c.was.length; k--)
    if (src.slice(0, k) + src.slice(k + c.was.length) === out && isGone(gone!, src.slice(k, k + c.was.length))) return true
  return false
}

/**
 * What a save may change besides the character, each by name. Either way a browser shows the file as the document is.
 */
const EXCEPTIONS: Record<string, (src: string, out: string, typed: string | null, gone: string | null) => boolean> = {
  // (after a `<br>` or at the end of a line, or beside another space: written as `&nbsp;`, in place of the white space)
  'a space a browser would not show is written &nbsp;': (src, out, typed, gone) => {
    const near = change(src, out)
    const runs = new Set([' ', ...[...src.slice(Math.max(0, near.at - 12), near.at + 12).matchAll(/\s+/g)].map((m) => m[0])])
    for (let p = out.indexOf('&nbsp;', Math.max(0, near.at - 12)); p >= 0 && p <= near.at + near.now.length + 6; p = out.indexOf('&nbsp;', p + 1))
      for (const w of runs) if (exact(src, out.slice(0, p) + w + out.slice(p + 6), typed, gone)) return true
    return false
  },
  // (white space after another shows nothing, until that other is taken: it then goes too, or it would show)
  'white space collapsed with the space taken away goes with it': (src, out, _, gone) => {
    if (gone !== ' ') return false
    const a = src.match(/\s+(<!--.*?-->)\s+/)
    return !!a && out === src.replace(a[0], a[1])
  },
}

/** '' when the change is the keystroke alone, the name of what allows more, else null */
function judge(src: string, out: string, typed: string | null, gone: string | null): string | null {
  if (exact(src, out, typed, gone)) return ''
  for (const [name, ok] of Object.entries(EXCEPTIONS)) if (ok(src, out, typed, gone)) return name
  return null
}

test('one character typed or taken away changes the source only there', async () => {
  const failed: string[] = []
  const used: Record<string, number> = {}
  let ran = 0
  for (const [name, src] of Object.entries(PAGES)) {
    const first = await open(src)
    const places = paragraphs(first.st.blocks)
    first.client.destroy()
    for (const p of places) {
      for (let o = 0; o <= p.text.length; o++) {
        for (const key of ['type', 'delete'] as const) {
          if (key === 'delete' && o === p.text.length) continue
          const d = await open(src)
          d.sel = { a: { pa: p.pa, o }, f: { pa: p.pa, o: key === 'type' ? o : o + 1 } }
          if (key === 'type') opInsert(d.editor, d.sel, 'Q')
          else opDelete(d.editor, d.sel)
          for (let i = 0; i < 2000 && d.editor.busy; i++) await new Promise((r) => setTimeout(r, 1))
          const images = await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>)
          const out = await saveHtml(d.base, d.st.blocks, (t) => docxBodyHtml([t], images, 'file'), images, (text) => d.client.call('text.reread', text, 'a.html') as Promise<any>)
          const why = judge(d.base, out.text, key === 'type' ? 'Q' : null, key === 'delete' ? p.text[o] : null)
          ran++
          if (why === null || out.lost.length) failed.push(`${name} ${key} ${p.pa}@${o} ${JSON.stringify(p.text)}: ${JSON.stringify(change(d.base, out.text))} ${out.lost.join(' | ')}`)
          else if (why) used[why] = (used[why] ?? 0) + 1
          d.client.destroy()
        }
      }
    }
  }
  if (process.env.HTML_KEYS) console.log(ran, used, failed.length)
  // (they stay few: more of them is a save that writes more than it did)
  expect(Object.values(used).reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(18)
  expect(failed.slice(0, Number(process.env.HTML_KEYS ?? 12))).toEqual([])
  expect(ran).toBeGreaterThan(400)
}, 600_000)
