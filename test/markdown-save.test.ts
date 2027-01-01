/**
 * One Markdown reader for the viewer (#173) and a save that loses nothing that was not edited (#174): the rows of both
 * issues and of the comment on #174, and what a save of any file must hold, each edit made by the editor's own
 * operations.
 */
import { describe, expect, test } from 'bun:test'
import { parasToDocx } from '../src/core/convert'
import { readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import { OpcPackage } from '../src/core/opc'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { key, nothing, unitsOfDoc, unitsOfSource, type Unit } from '../src/core/markdown/held'
import { parseSource } from '../src/core/markdown/blocks'
import { placesOf, resolve, runLists, type Table as Constructs } from '../src/core/markdown/marks'
import { saveMarkdown } from '../src/core/markdown/save'
import { markdownParas } from '../src/core/plain'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { docxToHtml, docxToText, pictureData } from '../src/react/file/text'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

async function editor(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  /** what the worker answers an edit with (list numbers), taken in */
  const settled = async () => {
    for (let i = 0; i < 3; i++) await new Promise((r) => setTimeout(r, 5))
    await client.call('dirty')
  }
  return { client, st, ed, settled }
}
type Doc = Awaited<ReturnType<typeof editor>>

/** each tag, comment, footnote, named character and picture shown as words: in which words, after how many characters */
const places = (units: Unit[], marked: Constructs) =>
  units.flatMap((u) => {
    const shown = resolve(u, marked).unit
    const words = runLists(shown).map((runs) => runs.map((r) => (r.math || r.pic !== undefined ? '?' : r.t)).join('')).join('|')
    return placesOf(shown).map((p) => `${words.replace(/\n/g, ' ')} @ ${p}`)
  })
/** those of the document that the saved file does not have where the document has them */
function misplaced(md: string, d: Doc, out: string) {
  const [was, now] = [unitsOfSource(md), unitsOfSource(out)]
  const there = places(now.units, now.marked)
  return places(unitsOfDoc(d.st.blocks), was.marked).filter((p) => {
    const i = there.indexOf(p)
    if (i >= 0) there.splice(i, 1)
    return i < 0
  })
}

/** the document a Markdown file opens as */
const open = async (md: string) => editor(new File([md], 'a.md'))

/** every paragraph with its path, in the cells of tables too */
function paragraphs(d: Doc): [string, Paragraph][] {
  return d.st.blocks.flatMap((b, i): [string, Paragraph][] => {
    if (b.t === 'p') return [[String(i), b]]
    if (b.t !== 'tbl') return []
    return (b as Table).rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => c.blocks.flatMap((p, pi): [string, Paragraph][] => (p.t === 'p' ? [[`${i}.${ri}.${ci}.${pi}`, p]] : []))))
  })
}
const textOf = (p: Paragraph) => runsText(p.runs as RRun[])
/** the path of the first paragraph that holds `word` */
function find(d: Doc, word: string): [string, Paragraph] {
  const all = paragraphs(d)
  const found = all.find(([, p]) => textOf(p) === word) ?? all.find(([, p]) => textOf(p).includes(word))
  if (!found) throw new Error(`no paragraph holds ${word}: ${paragraphs(d).map(([, p]) => textOf(p)).join(' / ')}`)
  return found
}
const at = (pa: string, o: number): Sel => ({ a: { pa, o }, f: { pa, o } })
/** `text` typed right after `word` */
function typeAfter(d: Doc, word: string, text = '!') {
  const [pa, p] = find(d, word)
  opInsert(d.ed, at(pa, textOf(p).indexOf(word) + word.length), text)
}
/** saved as the app saves it, its pictures with it */
const save = async (md: string, d: Doc) => {
  const { text, lost } = saveMarkdown(md, d.st.blocks, await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>))
  return { text, lost: lost.map((l) => l.what) }
}

/** the file saved after `!` is typed after `word` */
async function typed(md: string, word: string) {
  const d = await open(md)
  typeAfter(d, word)
  const out = await save(md, d)
  d.client.destroy()
  return out
}
/** the source with `!` after the last `word` of it */
const marked = (md: string, word: string) => {
  const i = md.lastIndexOf(word) + word.length
  return `${md.slice(0, i)}!${md.slice(i)}`
}

/** each paragraph of a text's document: what it is, and its text */
const shown = (md: string) =>
  markdownParas(md).map((p) => {
    const text = (runs: typeof p.runs) => runs.map((r) => (r.picture ? '▣' : r.math ? `⟨${r.math.tex}⟩` : r.href ? `[${r.text}](${r.href})` : r.set?.b ? `*${r.text}*` : r.text)).join('')
    if (p.table) return `table ${p.table.rows.map((r) => r.map((c) => text(c.paras[0].runs) + (c.paras[0].align === 'right' ? '→' : '')).join('|')).join('/')}`
    const kind = p.rule ? 'rule' : p.image ? 'drawing' : p.code !== undefined ? 'code' : p.heading ? `h${p.heading}` : p.list ? `${p.list === 'number' ? '1.' : '•'}${p.level ?? 0}${p.start ? `@${p.start}` : ''}` : 'p'
    return `${p.quote ? '>'.repeat(p.quote) : ''}${p.indent ? `+${p.indent} ` : ''}${kind} ${text(p.runs)}`.trim()
  })

describe('#173: a file is shown as CommonMark and GitHub read it', () => {
  const rows: [string, string, string[]][] = [
    ['1. with blank lines counts on', '1. alpha\n\n1. beta\n\n1. gamma\n', ['1.0 alpha', '1.0 beta', '1.0 gamma']],
    ['bullets inside numbered items', '1. one\n   - x\n1. two\n   - y\n1. three\n', ['1.0 one', '•1 x', '1.0 two', '•1 y', '1.0 three']],
    ['three levels', '- parent\n  - child\n    - grandchild\n', ['•0 parent', '•1 child', '•2 grandchild']],
    ['a paragraph inside an item', '1. a\n\n   more\n\n2. b\n', ['1.0 a', '+1 p more', '1.0 b']],
    ['a table with two hyphens', '| Name | Qty |\n|--|--|\n| apple | 2 |\n', ['table *Name*|*Qty*/apple|2']],
    ['a table: alignment, a bar in a cell', '| Name | Qty |\n|---|---:|\n| a \\| b | 2 |\n', ['table *Name*|*Qty*→/a | b|2→']],
    ['a rule', 'one\n\n---\n\ntwo\n', ['p one', 'rule', 'p two']],
    ['a setext heading', 'Title\n=====\n', ['h1 Title']],
    ['hard breaks', 'first  \nsecond\\\nthird\n', ['p first\nsecond\nthird']],
    ['bare and angle links', 'https://example.com/path and <https://example.com>\n', ['p [https://example.com/path](https://example.com/path) and [https://example.com](https://example.com)']],
    // (open, on purpose: nothing is fetched, so a picture of the web is its alt text as a link to it)
    ['a picture of the web', '![logo](https://example.com/l.png)\n', ['p [logo](https://example.com/l.png)']],
    ['a picture in the file', `![dot](${PNG})\n`, ['p ▣']],
    ['indented code', '    indented code\n    line two\n', ['code indented code\nline two']],
    ['a list in a quote', '> quote line one\n> - item in quote\n', ['>p quote line one', '>•0 item in quote']],
    // (HTML is read as GitHub reads it: see markdown-html.test.ts)
    ['HTML and a reference', '<!-- hidden comment -->\n\nx<br>y &copy;\n', ['p x\ny ©']],
  ]
  for (const [name, md, want] of rows) test(name, () => expect(shown(md)).toEqual(want))

  test('a picture that is no web address, and an address that may not be followed', () => {
    expect(shown('a ![logo](logo.png) b\n')).toEqual(['p a logo b'])
    expect(shown('![x](javascript:alert(1)) [y](data:text/html,z)\n')).toEqual(['p x y'])
    expect(markdownParas('![x](javascript:alert(1)) ![y](data:image/svg+xml;base64,PHN2Zz4=)').flatMap((p) => p.runs.filter((r) => r.href || r.picture))).toEqual([])
  })
})

describe('#174: one character typed, and only it changes in the file', () => {
  const rows: [string, string, string][] = [
    ['a table', '| Name | Qty |\n|---|---|\n| apple | 2 |\n', 'apple'],
    ['a nested list', '- parent\n  - child\n    - grandchild\n', 'grandchild'],
    ['a numbered list with bullets inside', '1. one\n   - x\n2. two\n', 'two'],
    ['a task list', '- [ ] one\n- [x] two\n', 'two'],
    ['a picture of the web beside the edit', 'see ![logo](https://example.com/l.png) here\n', 'here'],
    // the comment on #174
    ['a picture with a relative address', 'Edit me ![logo](logo.png) after.\n', 'after.'],
    ['a reference link', 'See [site][r] and Edit me\n\n[r]: https://example.com\n', 'Edit me'],
    ['a setext heading', 'Edit me\n=======\n', 'Edit me'],
    ['an address in angle brackets', 'see <https://example.com> Edit me\n', 'Edit me'],
    ['HTML and a comment', 'H<sub>2</sub>O <kbd>k</kbd> <!-- note --> Edit me\n', 'Edit me'],
    ['a footnote', 'text[^1] more.\n\n[^1]: note\n', 'more.'],
    ['numbers from 5', '5. five\n6. Edit me\n7. seven\n', 'Edit me'],
    ['task boxes', '- [ ] open\n- [x] done Edit me\n', 'Edit me'],
    ['star bullets', '* one\n* Edit me\n', 'Edit me'],
    ['a plus list before a numbered one', '+ a\n+ Edit me\n\n1. x\n', 'Edit me'],
    ['a wrapped paragraph', 'a paragraph of\nthree lines, Edit me\nwrapped\n', 'Edit me'],
    ['a link with a title', '[t](https://example.com "Title") Edit me\n', 'Edit me'],
    ['a hard break of two spaces', 'Edit me  \nnext\n', 'Edit me'],
    ['a hard break of a backslash', 'Edit me\\\nnext\n', 'Edit me'],
  ]
  for (const [name, md, word] of rows)
    test(name, async () => {
      expect(await typed(md, word)).toEqual({ text: marked(md, word), lost: [] })
    })
})

describe('two words typed in one paragraph of two lines', () => {
  for (const [md, want] of [
    ['> alpha\n> beta\n', '> alpha!\n> beta!\n'],
    ['alpha one\nbeta two\n', 'alpha! one\nbeta! two\n'],
    ['- alpha\n  beta\n', '- alpha!\n  beta!\n'],
  ])
    test(JSON.stringify(md), async () => {
      const d = await open(md)
      typeAfter(d, 'alpha')
      typeAfter(d, 'beta')
      expect(await save(md, d)).toEqual({ text: want, lost: [] })
      d.client.destroy()
    })
})

// ---------------------------------------------------------------- any file

let seed = 7
const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
const pick = <T>(a: T[]) => a[rnd(a.length)]
let made = 0
const w = () => `w${(made++).toString(36)}`
const ws = () => Array.from({ length: 1 + rnd(3) }, w).join(' ')
const inline = () => pick([ws, ws, ws, () => `**${w()}** ${w()}`, () => `${w()} *${w()}*`, () => `\`${w()}\` ${w()}`, () => `$${w()}$ ${w()}`, () => `[${w()}](http://e.com/${w()})`, () => `![${w()}](p.png)`, () => `~~${w()}~~ ${w()}`, () => `[${w()}][r] ${w()}`, () => `${w()} <sub>${w()}</sub>`, () => `${w()}<sup>${w()}</sup> <kbd>${w()}</kbd>`])()
const list = () => {
  const kind = pick(['-', '*', '+', '1.', '1)', '7.', 'task', 'all1'])
  const loose = !rnd(6)
  return Array.from({ length: 1 + rnd(4) }, (_, i) => {
    const mark = kind === 'task' ? '-' : kind === 'all1' ? '1.' : /\d/.test(kind) ? `${parseInt(kind) + i}${kind.slice(-1)}` : kind
    const c = ' '.repeat(mark.length + 1)
    const more = pick(['', '', '', `\n${c}${ws()}`, `\n\n${c}${ws()}`, `\n${c}- ${ws()}`, `\n\n${c}\`\`\`\n${c}${w()}\n${c}\`\`\``, `  \n${c}${ws()}`, `\n${ws()}`])
    return `${mark} ${kind === 'task' ? `[${pick([' ', 'x'])}] ` : ''}${inline()}${more}`
  }).join(loose ? '\n\n' : '\n')
}
const block = () =>
  pick([
    list,
    list,
    list,
    inline,
    () => `${ws()}\n${ws()}`,
    () => `${'#'.repeat(1 + rnd(6))} ${inline()}`,
    () => `${ws()}\n===`,
    () => `> ${inline()}`,
    () => `> ${ws()}\n${ws()}`,
    () => `> ${list().replace(/\n/g, '\n> ')}`,
    () => `> [!NOTE]\n> ${ws()}`,
    () => `| ${w()} | ${w()} |\n|---|--:|\n| ${inline()} | ${w()} |`,
    () => '```js\n' + ws() + '\n```',
    () => `    ${ws()}`,
    () => `$$\n${w()}\n$$`,
    () => '---',
    () => `<!-- ${w()} -->`,
    // (blocks that begin on the line of an item's marker, and pairs of them)
    () => `- \`\`\`sh\n  ${w()} ${w()}\n  \`\`\`\n- ${inline()}`,
    () => `1. ${inline()}\n2. \`\`\`\n   ${w()}\n   \`\`\`\n3. ${inline()}`,
    () => `- \`\`\`mermaid\n  graph TD; A-->B\n  \`\`\``,
    () => `- # ${w()}\n- ${inline()}`,
    () => `- > ${inline()}\n- ${w()}`,
    () => `- | ${w()} |\n  |---|\n  | ${w()} |`,
    () => `- ---\n- ${w()}`,
    () => `- - ${inline()}\n  - ${w()}`,
    () => `-     ${w()} ${w()}\n- ${w()}`,
    () => `- [ ] \`\`\`\n  ${w()}\n  \`\`\``,
  ])()
function file(): string {
  const front = !rnd(5) ? '---\ntitle: x\n---\n\n' : ''
  let md = front + Array.from({ length: 1 + rnd(7) }, block).join('\n\n') + '\n'
  if (md.includes('][r]')) md += '\n[r]: http://e.com/r "R"\n'
  if (!rnd(4)) md = md.replace(/\n/g, '\r\n')
  if (!rnd(6)) md = md.replace(/\r?\n$/, '')
  if (!rnd(8)) md = '\uFEFF' + md
  return md
}
const FILES = Array.from({ length: 80 }, file)

/** what a file holds, apart from how it is written */
const said = (units: Unit[]) => units.filter((u) => !nothing(u)).map((u) => key(u))
const meaning = (md: string) => said(unitsOfSource(md).units)
const held = (blocks: Block[]) => said(unitsOfDoc(blocks))
const lines = (s: string) => s.split(/\r?\n/)
/** how many lines at the start and at the end two texts share */
function shared(a: string[], b: string[]): [number, number] {
  let head = 0
  while (head < a.length && head < b.length && a[head] === b[head]) head++
  let tail = 0
  while (tail < a.length - head && tail < b.length - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++
  return [head, tail]
}

describe('any file', () => {
  test('saved without an edit, it is the file, byte for byte', async () => {
    for (const md of FILES) {
      const d = await open(md)
      expect(await save(md, d)).toEqual({ text: md, lost: [] })
      d.client.destroy()
    }
  }, 60_000)

  test('what the file opens as is what its document holds once written as a Word file and opened again', async () => {
    for (const md of FILES) {
      // (read as the converted copy of a Markdown file is: the marker of a picture counts in it alone)
      const doc = await DocxDocument.open(new OpcPackage(await ZipArchive.open(new BlobSource(await parasToDocx(markdownParas(md))))), 'word/document.xml')
      doc.markdown = true
      expect(held((await readDocx(doc)).blocks as Block[])).toEqual(meaning(md))
    }
  }, 60_000)

  test('a character typed: one line changes, the file reads as the document, and undone it is the file again', async () => {
    const inexact: string[] = []
    let edits = 0
    for (const md of FILES) {
      const d = await open(md)
      const all = paragraphs(d).filter(([, p]) => /w\w+/.test(textOf(p)))
      if (!all.length) continue
      const [pa, p] = pick(all)
      opInsert(d.ed, at(pa, textOf(p).length), 'Ω')
      edits++
      const { text, lost } = await save(md, d)
      // the certificate: what the saved text reads as is what the document holds
      expect(meaning(text)).toEqual(held(d.st.blocks))
      const [head, tail] = shared(lines(md), lines(text))
      const changed = lines(md).length - head - tail
      if (changed > 1 || text.replace('Ω', '') !== md) inexact.push(JSON.stringify([md, text, lost]))
      // twice the same, and saved over the saved file it stays
      expect((await save(md, d)).text).toBe(text)
      d.ed.undo()
      expect(await save(md, d)).toEqual({ text: md, lost: [] })
      d.client.destroy()
    }
    expect(edits).toBeGreaterThan(60)
    // (where a block cannot take the character into its own lines it is written again, and only then more changes)
    expect(inexact.length).toBeLessThanOrEqual(Math.ceil(edits / 20))
  }, 60_000)

  test('two copies of a shared document hold the same paragraphs', async () => {
    for (const md of FILES.slice(0, 20)) {
      const [a, b] = [await open(md), await open(md)]
      const of = (d: Doc) => paragraphs(d).map(([pa, p]) => [pa, p.pid, textOf(p)])
      expect(of(b)).toEqual(of(a))
      a.client.destroy()
      b.client.destroy()
    }
  }, 60_000)
})

// ---------------------------------------------------------------- edits of the structure

const LIST = '# Head  #\n\n1. alpha\n1. bravo [site][r]\n1. charlie\n\n| a | b |\n|---|--:|\n| c | d |\n\n*   tail <!-- kept -->\n\n[r]: http://e.com "R"\n'

/** the saved text reads as the document */
async function reads(md: string, { text, lost }: { text: string; lost: string[] }, d: Doc) {
  // (a block of HTML is one thing of a file, whose paragraphs units do not tell apart: the text opened again shows the same)
  if (![md, text].some((x) => unitsOfSource(x).units.some((u) => u.k === 'html'))) return expect(meaning(text)).toEqual(held(d.st.blocks))
  // (what is not kept is said)
  if (lost.length) return
  const again = await open(text)
  const words = (x: Doc) => paragraphs(x).map(([, p]) => textOf(p).trim()).filter(Boolean)
  expect(words(again)).toEqual(words(d))
  again.client.destroy()
}
/** the file saved after `change`: it reads as the document, and returns it */
async function changed(md: string, change: (d: Doc) => unknown) {
  const d = await open(md)
  await change(d)
  await d.settled()
  const out = await save(md, d)
  await reads(md, out, d)
  d.client.destroy()
  return out
}
/** the editor's caret, for the operations that take it from the view */
const caret = (d: Doc, word: string) => {
  const [pa, p] = find(d, word)
  const sel = at(pa, textOf(p).length)
  d.ed.input.sel = () => sel
  return sel
}
/** every line of the source outside `block` is in the saved text */
const outside = (text: string, ...block: string[]) => {
  for (const line of lines(LIST)) if (!block.includes(line)) expect(lines(text)).toContain(line)
}
const TABLE = ['| a | b |', '|---|--:|', '| c | d |']
const ITEMS = ['1. alpha', '1. bravo [site][r]', '1. charlie']

describe('edits of the structure: nothing outside what they touch changes, and no edit is lost', () => {
  test('a row added to a table', async () => {
    const out = await changed(LIST, (d) => {
      caret(d, 'd')
      d.ed.tableOp('rowBelow')
    })
    expect(out.lost).toEqual([])
    expect(out.text).not.toBe(LIST)
    outside(out.text)
  })

  test('a column added to a table', async () => {
    const out = await changed(LIST, (d) => {
      caret(d, 'd')
      d.ed.tableOp('colRight')
    })
    expect(out.lost).toEqual([])
    expect(out.text).not.toBe(LIST)
    outside(out.text, ...TABLE)
  })

  test('cells merged: said', async () => {
    const out = await changed(LIST, (d) => {
      caret(d, 'd')
      d.ed.input.sel = () => ({ a: { pa: find(d, 'c')[0], o: 0 }, f: { pa: find(d, 'd')[0], o: 1 } })
      expect(d.ed.mergeCells()).toBe(true)
    })
    expect(out.lost).toContain('cells')
    outside(out.text, ...TABLE)
    expect(out.text).toContain('c')
  })

  test('a new item by Enter', async () => {
    const out = await changed(LIST, async (d) => {
      const sel = caret(d, 'charlie')
      opEnter(d.ed, sel)
      await d.settled()
      opInsert(d.ed, at(String(Number(sel.f.pa) + 1), 0), 'delta')
    })
    expect(out.lost).toEqual([])
    expect(out.text).toContain('1. charlie\n1. delta\n')
    outside(out.text)
  })

  test('an item split, and two joined again', async () => {
    const out = await changed(LIST, async (d) => {
      const [pa] = find(d, 'alpha')
      opEnter(d.ed, at(pa, 2))
      await d.settled()
    })
    expect(out.text).toContain('al\n')
    expect(out.text).toContain('pha\n')
    outside(out.text, ...ITEMS)
    const joined = await changed(LIST, (d) => {
      const [pa] = find(d, 'charlie')
      opBackspace(d.ed, at(pa, 0))
    })
    expect(joined.text).toContain('charlie')
    outside(joined.text, ...ITEMS)
  })

  test('an item moved', async () => {
    const out = await changed(LIST, async (d) => {
      const [from, p] = find(d, 'alpha')
      const [to, q] = find(d, 'charlie')
      opEnter(d.ed, at(to, textOf(q).length))
      await d.settled()
      opInsert(d.ed, at(String(Number(to) + 1), 0), textOf(p))
      opDelete(d.ed, { a: { pa: from, o: 0 }, f: { pa: String(Number(from) + 1), o: 0 } })
    })
    const order = lines(out.text).flatMap((l) => (/^\d\. (\w+)/.exec(l) ? [/^\d\. (\w+)/.exec(l)![1]] : []))
    expect(order).toEqual(['bravo', 'charlie', 'alpha'])
    // (the item that was not moved keeps its source, the reference link with it)
    expect(out.text).toContain('1. bravo [site][r]\n')
    outside(out.text, ...ITEMS)
  })

  test('items cut and pasted', async () => {
    const held = new Map<string, string>()
    const data = { setData: (k: string, v: string) => void held.set(k, v), getData: (k: string) => held.get(k) ?? '', clearData: () => held.clear(), get types() { return [...held.keys()] }, files: [], items: [] } as unknown as DataTransfer
    const out = await changed(LIST, async (d) => {
      const [from] = find(d, 'alpha')
      const cut = { a: { pa: from, o: 0 }, f: { pa: String(Number(from) + 1), o: 0 } }
      d.ed.input.sel = () => cut
      expect(d.ed.copy(cut, data, true)).toBe(true)
      await d.settled()
      const [to, q] = find(d, 'charlie')
      opEnter(d.ed, at(to, textOf(q).length))
      await d.settled()
      expect(d.ed.pasteRich(at(String(Number(to) + 1), 0), data)).toBe(true)
    })
    const order = lines(out.text).flatMap((l) => (/^\d\. (\w+)/.exec(l) ? [/^\d\. (\w+)/.exec(l)![1]] : []))
    expect(order).toEqual(['bravo', 'charlie', 'alpha'])
    expect(out.text).toContain('1. bravo [site][r]\n')
    outside(out.text, ...ITEMS)
  })

  test('an item indented', async () => {
    const out = await changed(LIST, (d) => d.ed.indent(1, caret(d, 'charlie')))
    expect(out.lost).toEqual([])
    expect(out.text).toContain('   1. charlie')
    outside(out.text, ...ITEMS)
  })

  test('a paragraph taken out', async () => {
    const out = await changed(LIST, (d) => {
      const [pa] = find(d, 'Head')
      opDelete(d.ed, { a: { pa, o: 0 }, f: { pa: String(Number(pa) + 1), o: 0 } })
    })
    outside(out.text, '# Head  #', ...ITEMS)
    expect(out.text).not.toContain('Head')
  })

  test('underline, which Markdown has no way to say: said', async () => {
    const out = await changed(LIST, (d) => {
      const [pa] = find(d, 'alpha')
      d.ed.input.sel = () => ({ a: { pa, o: 0 }, f: { pa, o: 5 } })
      d.ed.toggle('u')
    })
    expect(out.lost).toContain('format')
    expect(out.text).toBe(LIST)
  })

  test('a block written again that held what the document does not: said', async () => {
    const out = await changed(LIST, (d) => d.ed.indent(1, caret(d, 'bravo')))
    // (its own text stands behind the new marks: nothing to say)
    expect(out.lost).toEqual([])
    expect(out.text).toContain('[')
  })
})

describe('an address written bare', () => {
  test('is a link in the document, and stays bare when the text beside it is edited', async () => {
    for (const [md, word] of [['see https://a.com/p\n', 'see'], ['see www.a.com and more\n', 'more']]) {
      expect(markdownParas(md)[0].runs.some((r) => r.href)).toBe(true)
      expect(await typed(md, word)).toEqual({ text: marked(md, word), lost: [] })
    }
    // (punctuation typed at its end is the sentence's, not the address's)
    for (const md of ['see https://a.com/p\n', 'see <https://a.com/p>\n', 'mail name@example.com\n', 'see https://a.com/p\n\nmore\n'])
      expect(await typed(md, md.includes('@') ? '.com' : '/p')).toEqual({ text: md.includes('<') ? md.replace('p>', 'p>!') : marked(md, md.includes('@') ? '.com' : '/p'), lost: [] })
    // (two of one address stay two)
    const twice = '<https://a.com> <https://a.com> end\n'
    const e = await open(twice)
    typeAfter(e, 'end')
    expect((await save(twice, e))).toEqual({ text: marked(twice, 'end'), lost: [] })
    opBackspace(e.ed, at('0', 1))
    expect((await save(twice, e)).text).not.toContain('https://a.com](')
    e.client.destroy()
    // (nor does a link with words of its own take what is typed after it)
    expect((await typed('[words](https://a.com/p)\n', 'words')).text).toBe('[words](https://a.com/p)!\n')
  })
})

describe('a link that was its own address follows its text', () => {
  /** `old` in the paragraph replaced by `now`, or `now` typed after `old`; the view keeps the old target until reopened */
  const edit = async (md: string, old: string, now: string, replace = true) => {
    const d = await open(md)
    const [pa, p] = find(d, old)
    const o = textOf(p).indexOf(old)
    opInsert(d.ed, { a: { pa, o: replace ? o : o + old.length }, f: { pa, o: o + old.length } }, now)
    await d.settled()
    const out = await save(md, d)
    d.client.destroy()
    return out
  }
  const links = (md: string) => markdownParas(md).flatMap((p) => (p.table ? p.table.rows.flat().flatMap((c) => c.paras[0].runs) : p.runs)).flatMap((r) => (r.href ? [r.href] : []))

  test('corrected, grown or changed, the file gets the text as typed', async () => {
    for (const [md, old, now, saved] of [
      ['see http://exmaple.com/x now\n', 'ma', 'am', 'see http://example.com/x now\n'],
      ['mail me@exmaple.com today\n', 'map', 'amp', 'mail me@example.com today\n'],
      ['go www.exmaple.com today\n', 'map', 'amp', 'go www.example.com today\n'],
      ['dl https://x.com/v1.2.3/app now\n', '2.3', '3.0', 'dl https://x.com/v1.3.0/app now\n'],
      ['| a |\n|-|\n| http://a.com/v1 |\n', 'v1', 'v2', '| a |\n|-|\n| http://a.com/v2 |\n'],
      ['- docs: https://a.com/v1/x\n', 'v1', 'v2', '- docs: https://a.com/v2/x\n'],
      ['<https://x.com/v1>\n', 'v1', 'v2', '<https://x.com/v2>\n'],
    ] as const) {
      const out = await edit(md, old, now)
      expect(out).toEqual({ text: saved, lost: [] })
      expect(links(out.text).join()).not.toContain('exmaple')
    }
    for (const [md, old, saved, to] of [
      ['see http://a.com here\n', 'a.com', 'see http://a.com/docs here\n', 'http://a.com/docs'],
      ['see http://a.com\n', 'a.com', 'see http://a.com/docs\n', 'http://a.com/docs'],
      ['see <http://a.com>\n', 'a.com', 'see <http://a.com/docs>\n', 'http://a.com/docs'],
    ] as const) {
      const out = await edit(md, old, '/docs', false)
      expect(out).toEqual({ text: saved, lost: [] })
      expect(links(out.text)).toEqual([to])
    }
  })

  test('typed before it with no space, it stays the link it is on the page; its text changed, what that says', async () => {
    expect(await edit('see <http://a.com>\n', 'see ', 'x', false)).toEqual({ text: 'see x<http://a.com>\n', lost: [] })
    const out = await edit('see http://a.com now\n', 'htt', 'ht')
    expect(out).toEqual({ text: 'see htp://a.com now\n', lost: [] })
    expect(links(out.text)).toEqual([])
  })

  test('text against it, put there or left there, stays text and it stays the link (#1763)', async () => {
    const A = 'https://example.com/downloads'
    // `old` taken out, or `now` typed behind it
    for (const [md, old, now, saved] of [
      [`See ${A} now\n`, ' ', '', `See<${A}> now\n`],
      [`See ${A}\n`, 'loads', 'bc', `See <${A}>bc\n`],
      [`See <${A}>\n`, 'loads', 'bc', `See <${A}>bc\n`],
      [`${A} (now)\n`, ' ', '', `<${A}>(now)\n`],
      [`${A} and ${A} and ${A}\n`, ' ', '', `<${A}>and ${A} and ${A}\n`],
      [`See ${A}, then\n`, 'loads', '2', `See <${A}>2, then\n`],
      [`> - **See** ${A}\n`, ' ', '', `> - **See**<${A}>\n`],
      ['| a | b |\n|---|---|\n| Mail me@a.com | x |\n', 'Mail ', 'X', '| a | b |\n|---|---|\n| Mail X<me@a.com> | x |\n'],
      ['Mail me@a.com or call\n', 'me@a.com', 'x', 'Mail <me@a.com>x or call\n'],
      // (the star of a note, and beside another address in brackets)
      [`See ${A} now\n`, 'loads', '*', `See ${A}* now\n`],
      [`See <${A}> now\n`, 'loads', '*', `See <${A}>\\* now\n`],
      [`<${A}> ${A} now\n`, ' ', '', `<${A}><${A}> now\n`],
      // (bare where it is still read: behind an opening bracket, before punctuation)
      [`See ${A} now\n`, 'See ', '(', `See (${A} now\n`],
      [`See ${A} now\n`, 'loads', '!', `See ${A}! now\n`],
      // (what an address goes on with makes it longer)
      [`See ${A}\n`, 'loads', '/new', `See ${A}/new\n`],
      [`See ${A}\n`, 'loads', '.html', `See ${A}.html\n`],
    ] as const) {
      const out = await edit(md, old, now, !now)
      expect(out).toEqual({ text: saved, lost: [] })
      const to = /^[/.]/.test(now) ? A + now : md.includes('me@') ? 'mailto:me@a.com' : A
      expect([saved, [...new Set(links(out.text))]]).toEqual([saved, [to]])
    }
    // (beside another address in brackets the line break of the file stays too)
    expect(await edit(`Mail <me@a.com> or\n${A} now\n`, 'or ', 'X', false)).toEqual({ text: `Mail <me@a.com> or\nX<${A}> now\n`, lost: [] })
    expect(await edit(`Mail <me@a.com>\n<${A}> now\n`, 'loads', 'X', false)).toEqual({ text: `Mail <me@a.com>\n<${A}>X now\n`, lost: [] })
    // (nor does the block under a heading written anew move away from it)
    expect(await edit(`- # Get ${A}\n- Milk\n`, 'Get ', 'X', false)).toEqual({ text: `- # Get X<${A}>\n- Milk\n`, lost: [] })
    expect(await edit(`# ${A}\nText\n`, 'loads', 'X', false)).toEqual({ text: `# <${A}>X\nText\n`, lost: [] })
    const d = await open(`#### Releases\n\n<${A}>\n\nThe newest one.\n`)
    opBackspace(d.ed, at(find(d, 'https')[0], 0))
    await d.settled()
    expect(await save(`#### Releases\n\n<${A}>\n\nThe newest one.\n`, d)).toEqual({ text: `#### Releases<${A}>\n\nThe newest one.\n`, lost: [] })
    d.client.destroy()
  })

  test('bold, or in an element, it stays so in brackets; a bar in it stays in its cell', async () => {
    for (const [md, old, now, saved] of [
      ['Go **https://a.com/x** now\n', 'com/x', 'bc', 'Go **<https://a.com/x>bc** now\n'],
      ['Go ~~https://a.com/x~~ now\n', 'com/x', 'bc', 'Go ~~<https://a.com/x>bc~~ now\n'],
      ['*https://a.com/x* now\n', ' ', '', '<em><https://a.com/x></em>now\n'],
      ['Go <a href="https://a.com/x">https://a.com/x</a> now\n', ' now', 'now', 'Go <a href="https://a.com/x">https://a.com/x</a>now\n'],
      ['| a |\n|---|\n| x https://a.com/a\\|b y |\n', ' y', 'y', '| a |\n|---|\n| x <https://a.com/a\\|b>y |\n'],
      // (`www.` is no address in brackets)
      ['Go www.a.com/x now\n', 'Go ', 'Go', 'Go[www.a.com/x](http://www.a.com/x) now\n'],
    ] as const)
      expect(await edit(md, old, now, now !== 'bc')).toEqual({ text: saved, lost: [] })
  })

  test('the star of a note in bold text, and a full stop before the bracket that closes, are not of it', async () => {
    expect(await edit('**See http://b.org the page** now\n', 'b.org', '*', false)).toEqual({ text: '**See <http://b.org>\\* the page** now\n', lost: [] })
    expect(await edit('Go (see <https://a.com/x>) now\n', 'com/x', '.', false)).toEqual({ text: 'Go (see <https://a.com/x>.) now\n', lost: [] })
  })

  test('a full stop typed behind one that the paragraph also has in brackets: the other lines stay', async () => {
    const md = '**See** <https://a.com/x> and\nhttps://a.com/x now\n'
    const d = await open(md)
    const [pa, p] = find(d, 'https')
    opInsert(d.ed, at(pa, textOf(p).lastIndexOf('com/x') + 5), '.')
    await d.settled()
    expect(await save(md, d)).toEqual({ text: md.replace('x now', 'x. now'), lost: [] })
    d.client.destroy()
  })

  test('typed past the punctuation after it, it keeps its address', async () => {
    const out = await edit('see <https://a.com/p>?\n', '?', ' Ω'.trim(), false)
    expect(out).toEqual({ text: 'see <https://a.com/p>?Ω\n', lost: [] })
  })

  test('a link given words of its own keeps its address, also when they are edited into one', async () => {
    const out = await edit('see [docs](http://a.com/x) now\n', 'doc', ' http://b.com/', false)
    expect(out).toEqual({ text: 'see [doc http://b.com/s](http://a.com/x) now\n', lost: [] })
  })
})

describe('what stands in a paragraph goes where its text goes', () => {
  /** the paragraph starting with `word` joined to the one before */
  const joined = async (md: string, word: string) => {
    const d = await open(md)
    const [pa, p] = find(d, word)
    opBackspace(d.ed, at(pa, textOf(p).indexOf(word)))
    await d.settled()
    const out = await save(md, d)
    d.client.destroy()
    return out
  }

  test('joined to the paragraph before, each thing is written as its source had it', async () => {
    for (const [md, word, saved] of [
      ['aaa\n\n![p](x.png) t\n', '\uFFFC t', 'aaa![p](x.png) t\n'],
      ['aaa\n\n![p](https://e.com/x.png) t\n', '\uFFFC t', 'aaa![p](https://e.com/x.png) t\n'],
      ['# Title\n\n![build](https://i.io/b.svg)\n', '\uFFFC', '# Title![build](https://i.io/b.svg)\n'],
      ['aaa\n\nH<kbd>2</kbd>O\n', 'H2O', 'aaaH<kbd>2</kbd>O\n'],
      ['aaa\n\nH<sub>2</sub>O\n', 'H2O', 'aaaH<sub>2</sub>O\n'],
      ['aaa\n\nsee <!-- c --> x\n', 'see', 'aaasee <!-- c --> x\n'],
      ['aaa\n\nsee [t](http://e.com "T")\n', 'see', 'aaasee [t](http://e.com "T")\n'],
      ['aaa\n\nsee [t][r]\n\n[r]: http://e.com\n', 'see', 'aaasee [t][r]\n\n[r]: http://e.com\n'],
      ['aaa\n\nsee &copy; x\n', 'see', 'aaasee &copy; x\n'],
      // (the end of an element shows nothing and stays where it was: what is joined goes before it)
      ['<details>\n<summary>s</summary>\n\nbody\n\n</details>\n\nafter\n', 'after', '<details>\n<summary>s</summary>\n\nbodyafter\n\n</details>\n'],
    ] as const)
      expect(await joined(md, word)).toEqual({ text: saved, lost: [] })
  })

  test('across a selection deleted, and before what was pasted in front of it', async () => {
    const md = 'one two\n\nthree <!-- note --> four\n'
    const d = await open(md)
    opDelete(d.ed, { a: { pa: find(d, 'one')[0], o: 3 }, f: { pa: find(d, 'three')[0], o: 5 } })
    await d.settled()
    expect(await save(md, d)).toEqual({ text: 'one <!-- note --> four\n', lost: [] })
    d.client.destroy()
    const pic = '![logo](logo.png) text\n'
    const e = await open(pic)
    opInsert(e.ed, at('0', 0), 'p1\np3')
    await e.settled()
    expect(await save(pic, e)).toEqual({ text: 'p1\n\np3![logo](logo.png) text\n', lost: [] })
    e.client.destroy()
  })

  test('what the user deleted is not reported', async () => {
    for (const [md, word] of [['aaa<br>bbb\n', '\n'], ['![logo](logo.png) our logo\n', '\uFFFC ']] as const) {
      const d = await open(md)
      const [pa, p] = find(d, word)
      const o = textOf(p).indexOf(word)
      opDelete(d.ed, { a: { pa, o }, f: { pa, o: o + word.length } })
      await d.settled()
      const out = await save(md, d)
      expect(out.lost).toEqual([])
      expect(out.text).not.toContain(md.startsWith('!') ? '![' : '<br>')
      d.client.destroy()
    }
  })

  test('text typed against a picture of the web leaves it a picture', async () => {
    for (const md of ['![build](https://img.shields.io/b.svg)\n', '# Proj ![build](https://img.shields.io/b.svg)\n']) {
      const d = await open(md)
      typeAfter(d, '\uFFFC', ' is green')
      await d.settled()
      expect(await save(md, d)).toEqual({ text: md.replace(')\n', ') is green\n'), lost: [] })
      d.client.destroy()
    }
  })

  test('a file of a comment only shows nothing, and what is typed is written beside it', async () => {
    const md = '<!-- old note -->\n'
    const d = await open(md)
    opInsert(d.ed, at('0', 0), 'new')
    await d.settled()
    expect(await save(md, d)).toEqual({ text: '<!-- old note -->\n\nnew\n', lost: [] })
    d.client.destroy()
  })
})

describe('every construct on either side of a join, a split, a selection deleted and a paste', () => {
  /** [as written, the words the document shows for it] */
  const CONSTRUCTS: [string, string][] = [
    ['![pic](x.png)', '\uFFFC'],
    ['![web](https://e.com/w.png)', '\uFFFC'],
    ['[![badge](https://i.io/b.svg)](https://ci.example.com)', '\uFFFC'],
    ['H<kbd>2</kbd>O', 'H<kbd>2</kbd>O'],
    ['<!-- note -->', '<!-- note -->'],
    ['[titled](http://e.com "T")', 'titled'],
    ['[referred][r]', 'referred'],
    ['<http://angle.example.com>', 'http://angle.example.com'],
    ['http://bare.example.com/p', 'http://bare.example.com/p'],
    ['me@example.com', 'me@example.com'],
    ['&copy;', '©'],
    ['$x_1$', 'x_1'],
    ['**bold**', 'bold'],
    ['`code`', 'code'],
  ]
  const DEFS = '\n[r]: http://ref.example.com\n'

  /** each construct whose words the document still holds is in the file as it was written, or the save says what is not */
  const kept = async (md: string, what: string, change: (d: Doc) => unknown) => {
    const d = await open(md)
    await change(d)
    await d.settled()
    const out = await save(md, d)
    const all = paragraphs(d).map(([, p]) => textOf(p))
    const moved = out.lost.length ? [] : misplaced(md, d, out.text).map((p) => `${what} ${JSON.stringify(md)} moved ${p}: ${JSON.stringify(out.text)}`)
    d.client.destroy()
    if (moved.length) return moved
    return CONSTRUCTS.filter(([lit, words]) => md.includes(lit) && all.some((t) => t.includes(words) || (lit.startsWith('$') && t.includes('￼'))) && !out.text.includes(lit) && !out.lost.length)
      .map(([lit]) => `${what} ${JSON.stringify(md)} lost ${lit} silently: ${JSON.stringify(out.text)}`)
  }
  const start = (d: Doc, word: string) => {
    const [pa, p] = find(d, word)
    return at(pa, textOf(p).indexOf(word))
  }

  test('nothing is lost unseen', async () => {
    const bad: string[] = []
    for (const [lit] of CONSTRUCTS) {
      // the construct in the second paragraph, joined to the first; in the first, with the second joined to it
      const second = `aaa\n\nsee ${lit} end\n${DEFS}`
      bad.push(...(await kept(second, 'join', (d) => opBackspace(d.ed, start(d, 'see ')))))
      const first = `see ${lit} end\n\nzzz\n${DEFS}`
      bad.push(...(await kept(first, 'join', (d) => opBackspace(d.ed, start(d, 'zzz')))))
      // split before and after it
      const one = `see ${lit} end\n${DEFS}`
      bad.push(...(await kept(one, 'split', (d) => opEnter(d.ed, start(d, ' end')))))
      bad.push(...(await kept(one, 'split', (d) => opEnter(d.ed, at(start(d, 'see').a.pa, 4)))))
      // a selection deleted across the two, the construct on either side of it
      bad.push(...(await kept(`one two\n\nthree ${lit} four\n${DEFS}`, 'delete', (d) => opDelete(d.ed, { a: { pa: start(d, 'one').a.pa, o: 3 }, f: { pa: start(d, 'three').a.pa, o: 5 } }))))
      bad.push(...(await kept(`one ${lit} two\n\nthree four\n${DEFS}`, 'delete', (d) => opDelete(d.ed, { a: { pa: start(d, 'two').a.pa, o: textOf(find(d, 'two')[1]).length - 1 }, f: { pa: start(d, 'four').a.pa, o: 6 } }))))
      // lines pasted in front of its paragraph
      bad.push(...(await kept(one, 'paste', (d) => opInsert(d.ed, start(d, 'see'), 'p1\np2 '))))
    }
    expect(bad).toEqual([])
  }, 60_000)

  test('edits inside and beside an address leave no link that says one address and leads to another', async () => {
    const bad: string[] = []
    for (const [md, word] of [
      ['see http://exmaple.com/x now\n', 'http://exmaple.com/x'],
      ['see <http://exmaple.com/x> now\n', 'http://exmaple.com/x'],
      ['see www.exmaple.com now\n', 'www.exmaple.com'],
      ['mail me@exmaple.com now\n', 'me@exmaple.com'],
      ['| a |\n|-|\n| http://exmaple.com/x |\n', 'http://exmaple.com/x'],
      ['- at http://exmaple.com/x\n', 'http://exmaple.com/x'],
      ['## http://exmaple.com/x\n', 'http://exmaple.com/x'],
    ] as const) {
      const at_ = word.indexOf('exma')
      for (const [from, to, typed_] of [[at_, at_ + 4, 'exam'], [word.length, word.length, '/more'], [word.length, word.length, '.'], [word.length - 1, word.length, ''], [0, 0, 'x'], [word.length, word.length, ' and more']] as const) {
        const d = await open(md)
        const [pa, p] = find(d, word)
        const o = textOf(p).indexOf(word)
        const sel = { a: { pa, o: o + from }, f: { pa, o: o + to } }
        if (typed_) opInsert(d.ed, sel, typed_)
        else opDelete(d.ed, sel)
        await d.settled()
        const out = await save(md, d)
        d.client.destroy()
        for (const p of markdownParas(out.text))
          for (const r of p.table ? p.table.rows.flat().flatMap((c) => c.paras[0].runs) : p.runs)
            if (r.href && !r.href.endsWith(r.text.replace(/^https?:\/\//, '').replace(/^mailto:/, ''))) bad.push(`${JSON.stringify(md)} ${from}-${to} ${typed_}: ${JSON.stringify(out.text)}`)
      }
    }
    expect([...new Set(bad)]).toEqual([])
  }, 60_000)
})

describe('two of a like are told apart by where each came from, not by what it looks like', () => {
  const B = 'https://img.shields.io/b.svg'
  const select = (d: Doc, word: string, length = word.length): Sel => {
    const [pa, p] = find(d, word)
    const o = textOf(p).indexOf(word)
    return { a: { pa, o }, f: { pa, o: o + length } }
  }
  const press = (d: Doc, s: Sel, what: 'b' | 'list') => {
    d.ed.input.sel = () => s
    d.ed.input.lastSel = s
    if (what === 'b') d.ed.toggle('b')
    else d.ed.toggleList('bullet')
  }
  const remove = (word: string) => (d: Doc) => opDelete(d.ed, select(d, word))
  const list = (word: string) => (d: Doc) => press(d, select(d, word), 'list')
  const clipboard = () => {
    const held = new Map<string, string>()
    return { setData: (k: string, v: string) => void held.set(k, v), getData: (k: string) => held.get(k) ?? '', clearData: () => held.clear(), get types() { return [...held.keys()] }, files: [], items: [] } as unknown as DataTransfer
  }
  const after = async (md: string, ...edits: ((d: Doc) => unknown)[]) => {
    const d = await open(md)
    for (const edit of edits) {
      await edit(d)
      await d.settled()
    }
    const out = await save(md, d)
    d.client.destroy()
    return out
  }
  const as = (text: string) => ({ text, lost: [] })

  test("a badge's word is also in another link", async () => {
    const md = `[the build log](http://ci.example) ![build](${B})\n`
    expect(await after(md, (d) => press(d, select(d, 'the'), 'b'))).toEqual(as(`[**the** build log](http://ci.example) ![build](${B})\n`))
  })

  test('a badge deleted does not come back in a link that holds its word', async () => {
    const rest = 'Install with [npm docs](https://docs.npmjs.com)\n'
    const md = `[![npm](${B})](https://npmjs.com/x) ${rest}`
    expect(await after(md, remove('\uFFFC '))).toEqual(as(rest))
    expect(await after(md, remove('\uFFFC '), list('Install'))).toEqual(as(`- ${rest}`))
  })

  test('one badge whose words hold the other’s', async () => {
    const md = `![npm downloads](${B}?d) ![npm](${B}?n)\n`
    const join_ = (d: Doc) => {
      const [pa] = find(d, '\uFFFC \uFFFC')
      opBackspace(d.ed, at(pa, 0))
    }
    expect(await after(`x\n\n${md}`, join_)).toEqual(as(`x${md}`))
  })

  test('two pictures with the same words, one deleted', async () => {
    const md = `![logo](a.png) and ![logo](b.png) end\n`
    expect(await after(md, remove('\uFFFC and '), list('\uFFFC'))).toEqual(as('- ![logo](b.png) end\n'))
  })

  test('two links with the same words and address, one deleted', async () => {
    const md = '[a](http://e.com "one") and [a](http://e.com "two")\n'
    expect(await after(md, remove('a and '), list('a'))).toEqual(as('- [a](http://e.com "two")\n'))
  })

  test('a link the user makes to an address the file has bare', async () => {
    const md = 'see http://example.com here\n\nvisit example.com now\n'
    const link = (d: Doc) => d.ed.setLink('http://example.com', select(d, 'example.com now', 11))
    expect(await after(md, link)).toEqual(as(md.replace('visit example.com', 'visit [example.com](http://example.com)')))
  })

  test('a link that says its own address, which is not read to its end where it stands bare', async () => {
    const at_ = 'https://example.org/'
    const made: [text: string, address: string, saved: string][] = [
      [`${at_}a(b)`, `${at_}a(b)`, `${at_}a(b)`],
      [`${at_}a)`, `${at_}a)`, `<${at_}a)>`],
      [`${at_}a|b)`, `${at_}a|b)`, `<${at_}a|b)>`],
      [`${at_}datamodel.html#object.__init__`, `${at_}datamodel.html#object.__init__`, `<${at_}datamodel.html#object.__init__>`],
      ['www.example.org/a)', 'http://www.example.org/a)', '[www.example.org/a)](<http://www.example.org/a)>)'],
      ['root@10.0.0.1', 'mailto:root@10.0.0.1', '[root@10.0.0.1](mailto:root@10.0.0.1)'],
      ['ann@example.org', 'mailto:ann@example.org', 'ann@example.org'],
    ]
    const file = (x: string) => `see ${x} now\n\n| a | b |\n| --- | --- |\n| of ${x.replace('|', '\\|')} then | c |\n`
    for (const [text, address, saved] of made) {
      const link = async (d: Doc) => {
        for (const word of ['see ', 'of ']) {
          const [pa, p] = find(d, word)
          const o = textOf(p).indexOf('here')
          opInsert(d.ed, { a: { pa, o }, f: { pa, o: o + 4 } }, text)
          await d.ed.setLink(address, { a: { pa, o }, f: { pa, o: o + text.length } })
        }
      }
      expect(await after(file('here'), link)).toEqual(as(file(saved)))
      const d = await open(file(saved))
      const links = paragraphs(d).flatMap(([, p]) => p.runs.flatMap((r) => (r.t === 'text' && r.href ? [[r.text, r.href]] : [])))
      d.client.destroy()
      expect(links).toEqual([[text, address], [text, address]])
    }
  })

  test('an address typed over a word that has letters of it is written as it is read: no backslash in it', async () => {
    const file = (x: string) => `See ${x} for *more*\n\n| a | b |\n| --- | --- |\n| See ${x} then | c |\n`
    const over = (text: string) => async (d: Doc) => {
      for (const [pa, p] of paragraphs(d)) {
        const o = textOf(p).indexOf('page')
        if (o >= 0) opInsert(d.ed, { a: { pa, o }, f: { pa, o: o + 4 } }, text)
      }
    }
    for (const address of ['https://example.org/~ann/', 'https://example.org/a_(b)_c', 'www.example.org/~page/?q=[a]&r=*', 'https://example.org/$a$/x'])
      expect(await after(file('page'), over(address))).toEqual(as(file(address)))
    // (but for what ends a cell)
    const [b, p] = file('page').split('\n\n')
    expect(await after(file('page'), over('https://example.org/a|b'))).toEqual(as(`${b.replace('page', 'https://example.org/a|b')}\n\n${p.replace('page', 'https://example.org/a\\|b')}`))
    // (what is no address keeps its backslashes)
    expect(await after(file('page'), over('~a~ *p* _g_ [e]'))).toEqual(as(file('\\~a\\~ \\*p\\* \\_g\\_ \\[e\\]')))
    // (nor does one in the text of a link, where it is no address)
    const linked = (x: string) => file(`[the ${x} now](https://other.example/)`)
    expect(await after(linked('page'), over('https://example.org/_a_/~x'))).toEqual(as(linked('https://example.org/\\_a\\_/\\~x')))
  })

  test('an address with a `&copy;` or a `\\(` in it: text where it is text, and a link that both readers take to the same address', async () => {
    const file = (x: string) => `See ${x} for *more*\n`
    const html = (x: string) => `<div>See ${x} for more</div>\n`
    const typed = (text: string, address?: string) => async (d: Doc) => {
      const [pa, p] = find(d, 'page')
      const o = textOf(p).indexOf('page')
      opInsert(d.ed, { a: { pa, o }, f: { pa, o: o + 4 } }, text)
      if (address) await d.ed.setLink(address, { a: { pa, o }, f: { pa, o: o + text.length } })
    }
    for (const end of ['?p=1&copy;=2', '?p=1&amp;b=2', '?p=1&#38;b']) {
      const [url, text] = [`https://example.org/${end}`, end.replace('&', '\\&')]
      // (bare, GitHub takes it as it stands and this reader for the character)
      expect(await after(file('page'), typed(url))).toEqual(as(file(`https\\://example.org/${text}`)))
      // (GitHub reads the names in the address of a link before its backslashes)
      expect(await after(file('page'), typed(url, url))).toEqual(as(file(`[https://example.org/${text}](${url.replace('&', '&amp;')})`)))
      expect(await after(html('page'), typed(url))).toEqual(as(html(url.replace('&', '&amp;'))))
    }
    // (so does GitHub with a backslash, which this reader takes out of a bare address: in angle brackets both leave it)
    for (const url of ['https://example.org/a\\(b', 'https://example.org/\\~ann/']) expect(await after(file('page'), typed(url, url))).toEqual(as(file(`<${url}>`)))
  })

  test('a line break deleted beside its tag written as text', async () => {
    const md = 'type \\<br> to break<br> now\n'
    const cut = (d: Doc) => {
      const [pa, p] = find(d, 'type')
      const o = textOf(p).indexOf('\n')
      opDelete(d.ed, { a: { pa, o }, f: { pa, o: o + 1 } })
    }
    // (as on a page, the space behind a `<br>` shows nothing)
    expect(await after(md, cut, list('type'))).toEqual(as('- type \\<br\\> to breaknow\n'))
  })

  test('what is cut and pasted, or copied, takes where it came from along', async () => {
    const md = `a ![web](${B}) <!-- note --> b\n\nc\n`
    const paste = (cut: boolean) => async (d: Doc) => {
      const data = clipboard()
      // (the picture through "b": the comment between them shows nothing)
      const s = select(d, '\uFFFC', '\uFFFC  b'.length)
      d.ed.input.sel = () => s
      d.ed.copy(s, data, cut)
      await d.settled()
      const [pa, p] = find(d, 'c')
      const to = paragraphs(d).at(-1)!
      expect(d.ed.pasteRich(at(to[0], textOf(to[1]).length), data)).toBe(true)
      void [pa, p]
    }
    const one = `![web](${B}) <!-- note --> b`
    expect(await after(md, paste(true))).toEqual(as(`a\n\nc${one}\n`))
    expect(await after(md, paste(false))).toEqual(as(`a ${one}\n\nc${one}\n`))
  })

  test('what is dragged takes where it came from along', async () => {
    const md = `a ![web](${B}) <!-- note --> b\n\nc\n`
    const drop = async (d: Doc) => {
      const data = clipboard()
      const from = select(d, '\uFFFC', '\uFFFC  b'.length)
      d.ed.drag(from, data)
      const to = paragraphs(d).at(-1)!
      expect(d.ed.pasteRich(at(to[0], 1), data)).toBe(true)
      await d.settled()
      opDelete(d.ed, from)
    }
    expect(await after(md, drop)).toEqual(as(`a\n\nc![web](${B}) <!-- note --> b\n`))
  })

  test('a picture pasted from another Markdown file is that picture', async () => {
    const other = await open(`![web](${B}?other)\n`)
    const data = clipboard()
    const s = select(other, '\uFFFC')
    other.ed.input.sel = () => s
    other.ed.copy(s, data, false)
    other.client.destroy()
    const out = await after(`![web](${B}) x\n`, (d) => d.ed.pasteRich(end(d, 'x'), data))
    expect(out).toEqual(as(`![web](${B}) x![web](${B}?other)\n`))
  })

  test('words typed that a picture or a comment also shows are words', async () => {
    const md = `![web](${B}) <!-- note -->\n\nsay\n`
    expect(await after(md, (d) => typeAfter(d, 'say', ' web <!-- note -->'))).toEqual(as(md.replace('say', 'say web \\<!-- note --\\>')))
  })

  test('what is typed into an address is not escaped', async () => {
    for (const typed_ of ['_page', '/~bob', '*x*', '&y=1']) expect(await after('see http://a.com/my now\n', (d) => typeAfter(d, '/my', typed_))).toEqual(as(`see http://a.com/my${typed_} now\n`))
    expect(await after('me@a.com\n', (d) => typeAfter(d, 'me', '_x'))).toEqual(as('me_x@a.com\n'))
  })

  test('code left against an address in angle brackets is not taken into it', async () => {
    const md = '<http://an.com/w915> `x`\n'
    const join_ = (d: Doc) => opDelete(d.ed, select(d, ' x', 1))
    expect(await after(md, join_)).toEqual(as('<http://an.com/w915>`x`\n'))
  })

  test('a file saved as it is reports nothing', async () => {
    for (const md of ['mailto:scyther@pokemon.com\n\nscyther@pokemon.com\n', 'a@b.com xmpp:scyther@pokemon.com\n']) expect(await after(md)).toEqual(as(md))
  })

  test('a Word file saved from a Markdown file holds no marks', async () => {
    const d = await open(`![web](${B}) <!-- note --> [t](http://e.com "T")\n`)
    typeAfter(d, '\uFFFC', ' x')
    await d.settled()
    const zip = await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob))
    expect(await zip.text('word/document.xml')).not.toContain('mdMark')
    d.client.destroy()
  })

  test('replacing a word in thousands of comments takes time in proportion', async () => {
    const md = Array.from({ length: 3000 }, (_, i) => `p${i} <!-- c${i} --> x\n`).join('\n')
    const d = await open(md)
    for (const [pa, p] of paragraphs(d)) opInsert(d.ed, at(pa, textOf(p).length), 'y')
    await d.settled()
    const t = performance.now()
    const out = await save(md, d)
    expect(performance.now() - t).toBeLessThan(6000)
    expect(out.lost).toEqual([])
    d.client.destroy()
  }, 120_000)
})

// (GitHub takes an address for a link behind any sign but a letter, with all that follows up to the next space: a
// backslash in it, or behind it, is a part of that link and shows)
describe('an address in a text, for both readers', () => {
  const H = 'https://example.org/'
  const file = (x: string) => `_See_ ${x} for __more__\n\n| a | b |\n| --- | --- |\n| _See_ ${x} then | c |\n`
  const wordsOf = (d: Doc) => paragraphs(d).map(([, p]) => textOf(p))

  /** the file `edit` leaves; opened again it shows what was shown */
  async function saved(md: string, edit: (d: Doc) => unknown) {
    const d = await open(md)
    await edit(d)
    await d.settled()
    const shown = wordsOf(d)
    const out = await save(md, d)
    d.client.destroy()
    const again = await open(out.text)
    expect(wordsOf(again)).toEqual(shown)
    again.client.destroy()
    return out
  }
  /** `text` in the place of "page" in every paragraph */
  const over = (text: string) => (d: Doc) => {
    for (const [pa, p] of paragraphs(d)) {
      const o = textOf(p).indexOf('page')
      if (o >= 0) opInsert(d.ed, { a: { pa, o }, f: { pa, o: o + 4 } }, text)
    }
  }
  const kept = (text: string) => ({ text, lost: [] })

  test('typed behind a quote mark or another sign it is written as it stands', async () => {
    for (const beside of ['"page"', "'page'", '“page”', 'a,page', '见page。'])
      for (const address of [`${H}~ann/`, `${H}Rome_(city)`, `${H}a_/b_`]) expect(await saved(file(beside), over(address))).toEqual(kept(file(beside.replace('page', address))))
  })

  test('so is one with its scheme in capitals, and one of FTP', async () => {
    for (const beside of ['page', '"page"'])
      for (const address of ['HTTPS://example.org/~ann/', 'Http://example.org/Rome_(city)', 'ftp://example.org/~ann/']) expect(await saved(file(beside), over(address))).toEqual(kept(file(beside.replace('page', address))))
  })

  test('where its signs would be marks it is text, and for GitHub too', async () => {
    const rows: [beside: string, text: string, saved: string][] = [
      ['"page"', `${H}#object.__init__`, '"https\\://example.org/#object.\\_\\_init\\_\\_"'],
      ['"page"', 'HTTPS://example.org/*a*', '"HTTPS\\://example.org/\\*a\\*"'],
      // (each address in it)
      ['"page"', `https://archive.example/${H}_a_`, '"https\\://archive.example/https\\://example.org/\\_a\\_"'],
      // (none to GitHub)
      ['"page"', 'www.example.org/_a_', '"www.example.org/\\_a\\_"'],
      // (this reader takes the backslash out of one that stands bare, GitHub does not)
      ['page', `${H}a\\(b`, 'https\\://example.org/a\\\\(b'],
      // (a sign right behind it that has to be escaped)
      ['page', `Ann <${H}x>`, 'Ann \\<https\\://example.org/x\\>'],
    ]
    for (const [beside, text, as] of rows) expect(await saved(file(beside), over(text))).toEqual(kept(file(as)))
    // (a mark with one that the line has)
    expect(await saved('_see "page" for_\n', over(`${H}Rome_(city)`))).toEqual(kept('_see "https\\://example.org/Rome\\_(city)" for_\n'))
    // (in a word neither sees an address)
    expect(await saved('~~mypages~~\n', over(`${H}~ann`))).toEqual(kept('~~myhttps://example.org/\\~anns~~\n'))
  })

  /** `text` typed into a new paragraph behind "one", and what the file then has there */
  const typed = (text: string, edit?: (d: Doc, pa: string) => unknown) =>
    saved('one\n', async (d) => {
      opEnter(d.ed, at('0', 3))
      opInsert(d.ed, at('1', 0), text)
      await edit?.(d, '1')
    })
  const anew = (text: string) => kept(`one\n\n${text}\n`)

  test('in a paragraph that is new', async () => {
    for (const text of [`"${H}~ann/"`, `"${H}Rome_(city)", ${H}_a_/b`]) expect(await typed(text)).toEqual(anew(text))
    expect(await typed(`"${H}#object.__init__"`)).toEqual(anew('"https\\://example.org/#object.\\_\\_init\\_\\_"'))
    // (signs of two addresses that make one mark)
    expect(await typed(`"${H}_next/a" and "${H}Rome_(city)"`)).toEqual(anew('"https\\://example.org/\\_next/a" and "https\\://example.org/Rome\\_(city)"'))
  })

  test('right behind code or a link, where this reader has none and GitHub one', async () => {
    for (const thing of ['`code`', '[other](https://other.example/)', '<https://other.example/>']) {
      const line = (x: string) => `See ${thing}${x} for more\n`
      expect(await saved(line('page'), over(`${H}_a_`))).toEqual(kept(line('https\\://example.org/\\_a\\_')))
      expect(await saved(line('page'), over(`${H}~ann/`))).toEqual(kept(line(`${H}~ann/`)))
    }
    // (the same in a paragraph that is new)
    expect(await typed(`other${H}_a_ now`, (d, pa) => d.ed.setLink('https://other.example/', { a: { pa, o: 0 }, f: { pa, o: 5 } }))).toEqual(anew('[other](https://other.example/)https\\://example.org/\\_a\\_ now'))
  })

  test('right before code, a formula or a link, which one of them would take into it, it is text', async () => {
    const link = '[other](https://other.example/)'
    const line = (x: string) => `See ${x} for more\n`
    for (const thing of ['`code`', '$x$', link])
      for (const [address, as] of [[`${H}_a_`, 'https\\://example.org/\\_a\\_'], ['ftp://example.org/x', 'ftp\\://example.org/x'], ['www.example.org/x', 'www\\.example.org/x'], ['ann_b@example.org', 'ann_b@example.org']])
        expect(await saved(line(`page${thing}`), over(address))).toEqual(kept(line(as + thing)))
    // (a "<" ends it for both)
    expect(await saved(line('page<https://other.example/>'), over(`${H}_a_`))).toEqual(kept(line(`${H}_a_<https://other.example/>`)))
    expect(await typed(`${H}_a_other`, (d, pa) => d.ed.setLink('https://other.example/', { a: { pa, o: 23 }, f: { pa, o: 28 } }))).toEqual(anew(`https\\://example.org/\\_a\\_${link}`))
    // (a part of one is made a link)
    expect(await typed(`${H}x`, (d, pa) => d.ed.setLink('https://other.example/', { a: { pa, o: 8 }, f: { pa, o: 15 } }))).toEqual(anew('https\\://[example](https://other.example/).org/x'))
  })

  test('a tag ends it where its text goes on without a space', async () => {
    const words = '(ftp://example.org/_a_'
    const edit = (d: Doc, pa: string) => {
      d.ed.input.sel = () => ({ a: { pa, o: 4 }, f: { pa, o: 4 + words.length } })
      d.ed.toggle('i')
    }
    expect(await typed(`see ${words}more`, edit)).toEqual(anew('see <em>(ftp\\://example.org/\\_a\\_</em>more'))
  })

  test('in the words of a link it is text, in which both read marks', async () => {
    const other = 'https://other.example/'
    /** the words linked, and behind them those of a second link */
    const linked = (words: string, more = '') =>
      typed(words + more, (d, pa) => {
        d.ed.setLink(other, { a: { pa, o: 0 }, f: { pa, o: words.length } })
        if (more) d.ed.setLink(`${other}2`, { a: { pa, o: words.length }, f: { pa, o: words.length + more.length } })
      })
    // (no sign of it is a mark)
    for (const words of [`see ${H}a_b/x now`, `see ${H}~ann/ now`, `see ${H}Rome_(city)`]) expect(await linked(words)).toEqual(anew(`[${words}](${other})`))
    expect(await linked(`see ${H}_a_/x now`)).toEqual(anew(`[see ${H}\\_a\\_/x now](${other})`))
    // (this reader takes a sign at the end off the address, and would leave the backslash before it)
    expect(await linked(`see ${H}_a_ now`)).toEqual(anew(`[see https\\://example.org/\\_a\\_ now](${other})`))
    expect(await linked(`see ${H}_a_`, 'more')).toEqual(anew(`[see https\\://example.org/\\_a\\_](${other})[more](${other}2)`))
    // (one typed there, in a line of the file)
    const line = (x: string) => `_See_ [the ${x} now](${other}) for __more__\n`
    expect(await saved(line('page'), over(`${H}~ann/`))).toEqual(kept(line(`${H}~ann/`)))
    expect(await saved(line('page'), over(`${H}_a_`))).toEqual(kept(line('https\\://example.org/\\_a\\_')))
  })

  test('what is typed behind one in quotes, or into one, leaves the rest of its paragraph as the file has it', async () => {
    const rows: [address: string, word: string, text: string][] = [
      [`"${H}x"`, 'x"', ','],
      [`"${H}x"`, 'x"', 'y'],
      [`"${H}a.html"`, 'a.', 'b'],
      [`${H}a.html`, 'a.', 'b'],
      [`"${H}x"`, 'org/', '~'],
    ]
    for (const [address, word, text] of rows) {
      const line = (x: string) => `_See_ ${x} for __more__\n`
      expect(await saved(line(address), (d) => typeAfter(d, word, text))).toEqual(kept(line(address.replace(word, word + text))))
    }
  })

  test('a line break behind one is written as two spaces, for GitHub takes a backslash there into the address', async () => {
    /** Shift+Enter in the place of the space before a word */
    const enter = (word: string) => (d: Doc) => {
      const [pa, p] = find(d, ` ${word}`)
      const o = textOf(p).indexOf(` ${word}`)
      opInsert(d.ed, { a: { pa, o }, f: { pa, o: o + 1 } }, '\n', { label: 'linebreak' })
    }
    expect(await saved(`*See* ${H}x for more\n`, enter('for'))).toEqual(kept(`*See* ${H}x  \nfor more\n`))
    expect(await saved(`- see **"www.example.org"** for more\n`, enter('for'))).toEqual(kept(`- see **"www.example.org"**  \n  for more\n`))
    // (a mail address and angle brackets end before it)
    for (const other of ['ann@example.org', `<${H}x>`]) expect(await saved(`*See* ${other} for more\n`, enter('for'))).toEqual(kept(`*See* ${other}\\\nfor more\n`))
    // one typed before a break of the file, which stays as it is before another word, and where something else is typed
    const line = (web: string, end = '\\', phone = 'Phone') => `_Web_: ${web}${end}\n${phone}\n`
    for (const around of ['page', '"page".']) expect(await saved(line(around), over(`${H}x`))).toEqual(kept(line(around.replace('page', `${H}x`), '  ')))
    expect(await saved(line('page'), over('none'))).toEqual(kept(line('none')))
    expect(await saved(line(`${H}x`), (d) => typeAfter(d, 'Phone', ': 1'))).toEqual(kept(line(`${H}x`, '\\', 'Phone: 1')))
  })
})

describe('a marked stretch whose text is no longer the words of its construct', () => {
  const sel = (d: Doc, word: string, from: number, to = from): Sel => {
    const [pa, p] = find(d, word)
    const o = textOf(p).indexOf(word)
    return { a: { pa, o: o + from }, f: { pa, o: o + to } }
  }
  const after = async (md: string, edit: (d: Doc) => unknown) => {
    const d = await open(md)
    await edit(d)
    await d.settled()
    const out = await save(md, d)
    const shownThen = paragraphs(d).map(([, p]) => textOf(p))
    d.client.destroy()
    return { ...out, shownThen }
  }
  const same = async (md: string, edit: (d: Doc) => unknown, text: string) => {
    const { shownThen: _, ...out } = await after(md, edit)
    expect(out).toEqual({ text, lost: [] })
  }

  test('a construct is written once: what is typed against it is text', async () => {
    await same('a<br> b\n', (d) => opInsert(d.ed, sel(d, '\n', 1), '<br>'), 'a<br>\\<br\\>b\n')
    await same('a <!-- n --> b\n', (d) => opInsert(d.ed, sel(d, 'b', 0), '<!-- n --> '), 'a <!-- n --> \\<!-- n --\\> b\n')
  })

  test('an address after a link that takes no address into it keeps both', async () => {
    const link = '[c](http://e.com "Tc")'
    for (const address of ['<http://an.com/w132>', '<me@ex.com>']) {
      const out = `${link}${address} x\n`
      await same(`- ${link}\n- ${address} x\n`, (d) => opDeleteForward(d.ed, sel(d, 'c', 1)), `- ${out}`)
      await same(`${link}\n\n${address} x\n`, (d) => opDeleteForward(d.ed, sel(d, 'c', 1)), out)
    }
  })

  /** [as written, its words] */
  const EACH: [string, string][] = [
    ['H<kbd>2</kbd>O', '2'],
    ['<span>zed</span>', 'zed'],
    // (a tag with no end stays as typed)
    ['H<kbd>2', '<kbd>'],
    ['[titled](http://e.com "T")', 'titled'],
    ['[referred][r]', 'referred'],
    ['<http://angle.example.com>', 'http://angle.example.com'],
    ['http://bare.example.com/p', 'http://bare.example.com/p'],
    ['&copy;', '©'],
    ['**bold**', 'bold'],
    ['`code`', 'code'],
  ]

  test('every construct, typed before, after and inside, its ends deleted, retyped and cased', async () => {
    const bad: string[] = []
    for (const [lit, words] of EACH) {
      const n = words.length
      // (the words stand elsewhere in the paragraph too)
      const plain = /^[\w ]+$/.test(words) ? words : 'other'
      const md = `${plain} see ${lit} end ${plain}\n\n[r]: http://ref.example.com\n`
      const where = (d: Doc, from: number, to = from): Sel => {
        const [pa, p] = find(d, 'see ')
        const o = textOf(p).indexOf(words, textOf(p).indexOf('see ') + 4)
        return { a: { pa, o: o + from }, f: { pa, o: o + to } }
      }
      const other = (c: string) => (c === c.toUpperCase() ? c.toLowerCase() : c.toUpperCase())
      const edits: [string, (d: Doc) => unknown][] = [
        ['before', (d) => opInsert(d.ed, where(d, 0), words)],
        ['after', (d) => opInsert(d.ed, where(d, n), words)],
        ['inside', (d) => opInsert(d.ed, where(d, 1), 'zq')],
        ['backspace at the end', (d) => opBackspace(d.ed, where(d, n))],
        ['delete at the end', (d) => opDeleteForward(d.ed, where(d, n - 1))],
        ['backspace at the start', (d) => opBackspace(d.ed, where(d, 1))],
        ['delete at the start', (d) => opDeleteForward(d.ed, where(d, 0))],
        ['first letter cased', (d) => opInsert(d.ed, where(d, 0, 1), other(words[0]))],
        ['last letter cased', (d) => opInsert(d.ed, where(d, n - 1, n), other(words[n - 1]))],
      ]
      for (const [what, edit] of edits) {
        const out = await after(md, edit)
        const say = `${what} of ${lit}: ${JSON.stringify(out.text)} ${out.lost}`
        // at most once, but where the words typed are an address themselves
        if (out.text.split(lit).length > 2 && !/^http/.test(words)) bad.push(`twice, ${say}`)
        // (a link or a tag edited in its marks may lose what does not show: said. Plain words never do)
        if (out.lost.length && /^[*`&]/.test(lit)) bad.push(`reported, ${say}`)
        const d = await open(out.text)
        const read = paragraphs(d).map(([, p]) => textOf(p))
        d.client.destroy()
        if (!out.lost.length && JSON.stringify(read) !== JSON.stringify(out.shownThen)) bad.push(`other words, ${say}: ${JSON.stringify(out.shownThen)}`)
      }
      // a letter deleted and typed again (the first of them would take the look of what is before it, as any text does)
      for (const k of n > 2 ? [1, n - 1] : []) {
        const out = await after(md, async (d) => {
          opDelete(d.ed, where(d, k, k + 1))
          await d.settled()
          const [pa, p] = find(d, 'see ')
          const o = textOf(p).indexOf(words.slice(0, k) + words.slice(k + 1), textOf(p).indexOf('see ') + 4)
          opInsert(d.ed, { a: { pa, o: o + k }, f: { pa, o: o + k } }, words[k])
        })
        if (out.text !== md || out.lost.length) bad.push(`retyped ${k} of ${lit}: ${JSON.stringify(out.text)} ${out.lost}`)
      }
    }
    expect(bad).toEqual([])
  }, 120_000)
})

describe('a picture named by an address is one item', () => {
  const B = 'https://img.shields.io/b.svg'
  const pictures = (d: Doc) =>
    paragraphs(d).flatMap(([pa, p]) => {
      let o = 0
      return p.runs.flatMap((r) => {
        const at_ = o
        o += r.t === 'text' ? r.text.length : 1
        return r.t === 'img' ? [{ pa, o: at_, x: r }] : []
      })
    })
  /** the `n`th picture, selected */
  const item = (d: Doc, n = 0): Sel => {
    const { pa, o } = pictures(d)[n]
    return { a: { pa, o }, f: { pa, o: o + 1 } }
  }
  const data = () => {
    const held = new Map<string, string>()
    return { setData: (k: string, v: string) => void held.set(k, v), getData: (k: string) => held.get(k) ?? '', clearData: () => held.clear(), get types() { return [...held.keys()] }, files: [], items: [] } as unknown as DataTransfer
  }
  const after = async (md: string, edit: (d: Doc) => unknown) => {
    const d = await open(md)
    await edit(d)
    await d.settled()
    const out = await save(md, d)
    d.client.destroy()
    return out
  }
  const as = (text: string) => ({ text, lost: [] })

  /** [name, a file, the alt texts of its pictures]: each has the word "zz" in the paragraph of its first picture */
  const FILES: [string, string, string[]][] = [
    ['alt over two lines', 'zz ![long\nalt text](i/l.png) b\n', ['long alt text']],
    ['alt over two lines, in a list', '- zz ![long\n  alt](x.png)\n', ['long alt']],
    ['alt over two lines, in a quote', '> zz ![long\n> alt](x.png)\n', ['long alt']],
    ['alt over two lines, a badge', 'zz [![long\nalt](https://i.io/a.svg)](http://u.com)\n', ['long alt']],
    ['blank alt', 'zz ![ ](i/x.png) b\n', [' ']],
    ['empty alt', 'zz ![](docs/shot.png) here\n', ['']],
    ['spaces around the alt', 'zz ![ my  logo ](i/x.png) b\n', [' my  logo ']],
    ['a bracket in the alt', 'zz ![lo\\]go](i/l.png)\n', ['lo]go']],
    ['a pipe in a cell', '| zz ![a\\|b](i/l.png) | c |\n|---|---|\n| d | e |\n', ['a|b']],
    ['a heading', '# zz ![logo](i/l.png)\n', ['logo']],
    ['a list', '1. zz ![logo](i/l.png)\n2. two\n', ['logo']],
    ['linked', `zz [![build](${B})](https://ci.example "T")\n`, ['build']],
    ['by reference', 'zz ![logo][l] and ![other][] and ![short]\n\n[l]: i/l.png\n[other]: i/o.png\n[short]: i/s.png "S"\n', ['logo', 'other', 'short']],
    ['a title, a protocol-relative address, one with a space', 'zz ![a](i/a.png "T") ![b](//cdn.example/b.png) ![c](<my pic.png>)\n', ['a', 'b', 'c']],
    ['two alike', 'zz ![x](i/x.png) ![x](i/x.png)\n', ['x', 'x']],
    ['two of one address, two words', 'zz ![one](i/x.png) ![two](i/x.png)\n', ['one', 'two']],
    ['a kind that is not taken', 'zz ![d](data:image/svg+xml;base64,PHN2Zy8+)\n', ['d']],
    ['badges a line each', `zz [![a](${B}?a)](https://a.example)\n[![b](${B}?b)](https://b.example)\n![c](${B}?c)\nafter them\n`, ['a', 'b', 'c']],
    ['pictures a line each, in a list', '- zz\n  ![a](a.png)\n  ![b](b.png)\n', ['a', 'b']],
  ]

  test('it opens as one item, and an edit elsewhere in its paragraph changes only what was edited', async () => {
    const bad: unknown[] = []
    for (const [name, md, alts] of FILES) {
      const d = await open(md)
      const found = pictures(d)
      expect([name, found.map((p) => p.x.alt ?? ''), found.every((p) => !!p.x.away && !p.x.target)]).toEqual([name, alts, true])
      expect(await save(md, d)).toEqual(as(md))
      typeAfter(d, 'zz', '!')
      await d.settled()
      const out = await save(md, d)
      if (out.text !== md.replace('zz', 'zz!') || out.lost.length) bad.push([name, out])
      d.client.destroy()
    }
    expect(bad).toEqual([])
  }, 60_000)

  test('Backspace beside it takes it out, typing beside it is text, and two alike are two', async () => {
    const md = 'see ![logo](i/l.png) here\n'
    expect(await after(md, (d) => opBackspace(d.ed, at('0', 5)))).toEqual(as('see  here\n'))
    expect(await after(md, (d) => opInsert(d.ed, at('0', 5), ' logo'))).toEqual(as('see ![logo](i/l.png) logo here\n'))
    expect(await after(md, (d) => opInsert(d.ed, at('0', 4), 'logo '))).toEqual(as('see logo ![logo](i/l.png) here\n'))
    expect(await after(md, (d) => opEnter(d.ed, at('0', 5)))).toEqual(as('see ![logo](i/l.png)\n\nhere\n'))
    const two = '![x](i/x.png "1") ![x](i/x.png "2")\n'
    expect(await after(two, (d) => opDelete(d.ed, item(d, 0)))).toEqual(as('![x](i/x.png "2")\n'))
    expect(await after(two, (d) => opBackspace(d.ed, at('0', 3)))).toEqual(as('![x](i/x.png "1")\n'))
  })

  test('cut and pasted in its file, and undone', async () => {
    const md = `a [![b](${B})](https://ci.example "T") c\n\n![logo][l]\n\nend\n\n[l]: i/l.png\n`
    const d = await open(md)
    for (let n = 0; n < 2; n++) {
      const clipboard = data()
      const s = item(d)
      d.ed.input.sel = () => s
      expect(d.ed.copy(s, clipboard, true)).toBe(true)
      await d.settled()
      const [pa, p] = find(d, 'end')
      expect(d.ed.pasteRich(at(pa, textOf(p).length), clipboard)).toBe(true)
      await d.settled()
    }
    expect(await save(md, d)).toEqual(as(`a  c\n\nend[![b](${B})](https://ci.example "T")![logo][l]\n\n[l]: i/l.png\n`))
    for (let i = 0; i < 4; i++) {
      d.ed.undo()
      await d.settled()
    }
    expect(await save(md, d)).toEqual(as(md))
    d.client.destroy()
  })

  test('copied into another file, it is written there by its address and alt', async () => {
    const d = await open(`a [![b](${B})](https://ci.example "T") ![logo](<i/my logo.png>) c\n`)
    const clipboard = data()
    const s: Sel = { a: { pa: '0', o: 2 }, f: { pa: '0', o: pictures(d).at(-1)!.o + 1 } }
    d.ed.input.sel = () => s
    d.ed.copy(s, clipboard, false)
    const other = await open('to \n\nend\n')
    expect(other.ed.pasteRich(at('1', 3), clipboard)).toBe(true)
    await other.settled()
    expect(pictures(other).map((p) => p.x.alt)).toEqual(['b', 'logo'])
    const out = await save('to \n\nend\n', other)
    expect(out).toEqual({ text: `to \n\nend[![b](${B})](https://ci.example "T") ![logo](<i/my logo.png>)\n`, lost: [] })
    d.client.destroy()
    other.client.destroy()
  })

  test('the picture tools are not offered for it', async () => {
    const d = await open('![logo](i/l.png)\n')
    expect(d.ed.state(item(d))?.img).toBeUndefined()
    d.ed.input.sel = () => item(d)
    d.ed.resizeImage(2)
    await d.settled()
    expect(pictures(d)[0].x.w).toBe(0)
    d.client.destroy()
  })

  test('a Word file, a web page and a clipboard other programs read have its words, and fetch nothing', async () => {
    const md = `![web](${B}) [![badge](${B}?b)](https://ci.example) ![rel](//server/share/x.png) ![](docs/shot.png) x\n`
    const d = await open(md)
    const clean = async () => {
      const zip = await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob))
      const [xml, rels] = [await zip.text('word/document.xml'), await zip.text('word/_rels/document.xml.rels')]
      expect(xml).not.toMatch(/mdPic|mdMark|r:link|r:embed|<w:drawing/)
      expect([...xml.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')).toContain('web badge rel docs/shot.png x')
      expect(rels).not.toMatch(/relationships\/image/)
    }
    await clean()
    // (and as written again from the model)
    typeAfter(d, ' x', '!')
    await d.settled()
    await clean()
    const page = docxToHtml(d.st.blocks)
    expect(page).not.toMatch(/<img|src=|data-oe/)
    expect(page).toContain(`<a href="${B}">web</a>`)
    expect(docxToText(d.st.blocks)).toContain('web badge rel docs/shot.png x!')
    const clipboard = data()
    const s: Sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: pictures(d).at(-1)!.o + 1 } }
    d.ed.copy(s, clipboard, false)
    expect(clipboard.getData('text/html')).not.toMatch(/<img|src=/)
    expect(clipboard.getData('text/plain')).toBe('web badge rel docs/shot.png')
    // pasted into a Word document: words and links, no picture
    const other = await editor(await parasToDocx([{ runs: [{ text: 'to ' }] }]))
    expect(other.ed.pasteRich(at('0', 3), clipboard)).toBe(true)
    await other.settled()
    expect(pictures(other)).toEqual([])
    expect(paragraphs(other).map(([, p]) => textOf(p))).toEqual(['to web badge rel docs/shot.png'])
    other.client.destroy()
    d.client.destroy()
  }, 60_000)

  test('a PDF of the document has its box, and nothing of its address but a link around it', async () => {
    const d = await open(`zz ![logo](i/l.png) [![build](${B})](https://ci.example) ![](a/shot.png)\n`)
    const pdf = (await d.client.call('pdf', {})) as Blob
    const s = new TextDecoder('latin1').decode(new Uint8Array(await pdf.arrayBuffer()))
    expect(s).toContain('(https://ci.example)')
    expect(s).not.toContain('img.shields.io')
    d.client.destroy()
  }, 60_000)
})

describe('time', () => {
  test('opening and saving an edited file take time in proportion to it', async () => {
    const of = (n: number) => Array.from({ length: n }, (_, i) => (i % 3 ? `- item ${i} **bold** [r][r]` : `Paragraph ${i} with *text* and \`code\`\nover two lines`)).join('\n\n') + '\n\n[r]: http://e.com\n'
    const time = async (n: number) => {
      const md = of(n)
      const d = await open(md)
      for (const [pa, p] of paragraphs(d).filter((_, i) => i % 10 === 0)) opInsert(d.ed, at(pa, textOf(p).length), 'x')
      // (the best of three: a pause of the machine is not the save's)
      let best = Infinity
      for (let k = 0; k < 3; k++) {
        const t = performance.now()
        unitsOfSource(md)
        await save(md, d)
        best = Math.min(best, performance.now() - t)
      }
      d.client.destroy()
      return best
    }
    await time(500)
    // eight times the file: in proportion about 8 times as long, by the square 64 times
    expect((await time(4000)) / Math.max(1, await time(500))).toBeLessThan(32)
  }, 120_000)
})

// ---------------------------------------------------------------- what a save must not add, and must not drop

/** what a text holds that is more than text */
const constructs = (md: string) => [...parseSource(md, true).constructs.values()].flat().map((c) => `${c.kind} ${c.lit}`)
/** what `a` has that `b` does not, counted */
const more = (a: string[], b: string[]) => {
  const left = [...b]
  return a.filter((x) => {
    const i = left.indexOf(x)
    if (i >= 0) left.splice(i, 1)
    return i < 0
  })
}

const PNG2 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const GIF = 'R0lGODlhAQABAIAAAP///wAAACH5BAEAAAAALAAAAAABAAEAAAICRAEAOw=='
const file_ = (b64: string, name: string, type: string) => new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], name, { type })
/** a picture is measured by the browser: here every one is one point square */
async function inserted(d: Doc, picture: File, at_: Sel) {
  const g = globalThis as { Image?: unknown }
  const had = 'Image' in g
  const was = g.Image
  g.Image = class {
    naturalWidth = 1
    naturalHeight = 1
    width = 1
    height = 1
    onload?: () => void
    set src(_: string) {
      queueMicrotask(() => this.onload?.())
    }
  }
  try {
    await d.ed.insertImages([picture], at_)
    await d.settled()
  } finally {
    // (taken away where there was none: other files of the same run look whether there is one)
    if (had) g.Image = was
    else delete g.Image
  }
}
const end = (d: Doc, word: string) => {
  const [pa, p] = find(d, word)
  return at(pa, textOf(p).length)
}
/** `text` typed at the end of the paragraph that holds `word`: the file saved, checked to add nothing live */
async function appended(md: string, word: string, text: string) {
  const d = await open(md)
  opInsert(d.ed, end(d, word), text)
  await d.settled()
  const out = await save(md, d)
  await reads(md, out, d)
  d.client.destroy()
  return out
}

describe('text typed stays text', () => {
  const rows: [string, string][] = [
    ['a generic type', ' Array<string>'],
    ['a comment', ' <!-- secret -->'],
    ['the start of a comment', ' <!--'],
    ['a line break tag', ' <br> here'],
    ['a picture tag', ' <img src=http://e.com/t.gif>'],
    ['a script', ' <script>x</script>'],
    ['a character reference', ' &copy;'],
    ['a picture', ' ![a](b)'],
    ['a footnote mark', ' [^1]'],
    ['two dollars', ' $x$'],
  ]
  for (const [name, typed_] of rows)
    test(name, async () => {
      for (const md of ['alpha omega\n\nbeta\n', '# alpha omega\n\nbeta\n', '- alpha omega\n- beta\n', '| alpha omega |\n|---|\n| beta |\n']) {
        const out = await appended(md, 'alpha omega', typed_)
        expect(more(constructs(out.text), constructs(md))).toEqual([])
        expect(out.lost).toEqual([])
        expect(out.text).toContain('beta')
      }
    })

  test('in a block of HTML, where a backslash escapes nothing, `<` is written as `&lt;`', async () => {
    const out = await appended('<details>\nalpha omega\n', 'omega', ' <!-- x')
    expect(out).toEqual({ text: '<details>\nalpha omega &lt;!-- x\n', lost: [] })
  })

  /** `word` formatted, then saved */
  const formatted = (md: string, word: string, look: { i?: boolean; strike?: boolean }) =>
    changed(md, async (d) => {
      const [pa, p] = find(d, word)
      const o = textOf(p).indexOf(word)
      d.ed.input.sel = () => ({ a: { pa, o }, f: { pa, o: o + word.length } })
      d.ed.format(look, look)
      await d.settled()
    })

  test('a mark in a block of HTML, where nothing Markdown is read, is written as its tag', async () => {
    const md = '<div class="x"> raw html block </div>\n\nafter\n'
    expect(await formatted(md, 'raw', { i: true })).toEqual({ text: '<div class="x"> <em>raw</em> html block </div>\n\nafter\n', lost: [] })
    expect(await formatted(md, 'block', { strike: true })).toEqual({ text: '<div class="x"> raw html <s>block</s> </div>\n\nafter\n', lost: [] })
    // on a later line of the block, and in one that lasts past blank lines
    expect(await formatted('<div>\nalpha omega\n</div>\n', 'omega', { i: true })).toEqual({ text: '<div>\nalpha <em>omega</em>\n</div>\n', lost: [] })
    expect(await formatted('<pre>\n\nalpha omega\n\n</pre>\n', 'omega', { i: true })).toEqual({ text: '<pre>\n\nalpha <em>omega</em>\n\n</pre>\n', lost: [] })
    // and not in the paragraph after it
    expect((await formatted(md, 'after', { i: true })).text).toBe('<div class="x"> raw html block </div>\n\n*after*\n')
  })

  test('`<` typed in a block that a block of HTML runs on into is written as `&lt;`', async () => {
    for (const md of ['<div>\n# alpha omega\n', '<div>\n- alpha omega\n', '<pre>\n\nalpha omega\n', '- <div>\n  alpha omega\n']) {
      const out = await appended(md, 'omega', ' <b>x')
      expect(out.text).toContain('omega &lt;b&gt;x')
      expect(out.lost).toEqual([])
    }
  })

  test('a paragraph written anew in a block of HTML keeps its lines, their indents and hard breaks', async () => {
    for (const md of [
      '<pre>\nalpha one\n  two omega\n    three\n</pre>\n',
      '<div>\nalpha one\n  two omega\n</div>\n',
      '<table>\n  <tr>\n    <td>alpha omega</td>\n  </tr>\n</table>\n',
      '<span>\nalpha one\n  two omega\n',
      '<pre>\n\n   alpha one\n two omega\n</pre>\n',
      '<pre>\nalpha one\\\n  two omega\n</pre>\n',
      '<pre>\nalpha one  \n\ttwo omega\n</pre>\n',
      '> <pre>\n> alpha one\n>   two omega\n> </pre>\n',
      '- <pre>\n  alpha one\n    two omega\n  </pre>\n',
      '<pre>\nalpha `one\ntwo` omega\n</pre>\n',
      '<pre>\nalpha [one\ntwo](/u) omega\n</pre>\n',
    ]) {
      expect(await formatted(md, 'omega', { i: true })).toEqual({ text: md.replace('omega', '<em>omega</em>'), lost: [] })
      expect(await changed(md, (d) => typeAfter(d, 'omega', ' more'))).toEqual({ text: md.replace('omega', 'omega more'), lost: [] })
    }
  })

  test('a line of a block of HTML that the save cannot keep is reported', async () => {
    const md = '<pre>\nalpha one\n  two omega\n</pre>\n'
    const out = await changed(md, async (d) => {
      const [pa] = find(d, 'omega')
      d.ed.setPara({ style: 'Heading1' }, {}, at(pa, 0))
      await d.settled()
    })
    expect(out.lost).toContain('html')
  })

  // (one line before #1408, which asks for the lines of the source wherever the words stay)
  test('outside HTML a paragraph written anew keeps its lines, and nothing in it starts a block or stops being text', async () => {
    const md = 'alpha one\n2. two\n#tag\n-x\n=y\n| z\nomega\n'
    const out = await formatted(md, 'omega', { i: true })
    expect(out.lost).toEqual([])
    expect(out.text).toBe(md.replace('omega', '*omega*'))
    expect(shown(out.text)).toHaveLength(1)
  })

  test('nothing is Markdown in a block of HTML, so what is typed there needs no escape', async () => {
    expect(await appended('<div>\nalpha omega\n', 'omega', ' 2*3')).toEqual({ text: '<div>\nalpha omega 2*3\n', lost: [] })
  })

  test('a word replaced by the start of a comment hides nothing', async () => {
    const out = await changed('alpha word\n\nbeta\n', (d) => {
      const [pa] = find(d, 'alpha')
      opInsert(d.ed, { a: { pa, o: 6 }, f: { pa, o: 10 } }, '<!--')
    })
    expect(out.text).toBe('alpha \\<!--\n\nbeta\n')
  })

  test('a "!" typed against "\\![foo]" does not make a picture of the link', async () => {
    const md = '\\![foo] end\n\n[foo]: /url\n'
    const out = await appended(md, 'end', 's')
    expect(constructs(out.text).filter((x) => x.startsWith('picture'))).toEqual([])
  })
})

describe('pictures added', () => {
  test('are written, whatever their parts are called, and are not taken for another', async () => {
    const md = `![one](data:image/png;base64,${PNG2})\n\nend\n`
    const d = await open(md)
    await inserted(d, file_(GIF, 'x.gif', 'image/gif'), end(d, 'end'))
    const out = await save(md, d)
    expect(out.text).toContain(`![one](data:image/png;base64,${PNG2})`)
    expect(out.text).toContain(`data:image/gif;base64,${GIF}`)
    expect(out.lost).toEqual([])
    d.client.destroy()
  })

  test('in a table cell and in a list item', async () => {
    for (const md of ['| a |\n|---|\n| one |\n\nend\n', '- one\n- two\n\nend\n']) {
      const d = await open(md)
      await inserted(d, file_(PNG2, 'x.png', 'image/png'), end(d, 'one'))
      const out = await save(md, d)
      expect(out.text).toContain(`data:image/png;base64,${PNG2}`)
      expect(out.text).toContain('end')
      d.client.destroy()
    }
  })
})

describe('an item that begins with another block', () => {
  const rows: [string, string][] = [
    ['fenced code', '- ```sh\n  npm word\n  ```\n- then\n'],
    ['fenced code in a numbered list', '1. first\n2. ```sh\n   npm word\n   ```\n3. then\n'],
    ['a diagram', '- ```mermaid\n  graph TD; A-->B\n  ```\n\nword\n'],
    ['a heading', '- # word\n- then\n'],
    ['a quote', '- > word\n- then\n'],
    ['a table', '- | a |\n  |---|\n  | word |\n\nthen\n'],
    ['a rule', '- ---\n- word\n'],
    ['a list', '- - word\n  - then\n'],
    ['indented code', '-     word\n- then\n'],
    ['a task box', '- [ ] ```\n  word\n  ```\n- then\n'],
  ]
  for (const [name, md] of rows)
    test(name, async () => {
      const out = await appended(md, 'word', 'Z')
      expect(out).toEqual({ text: md.replace('word', 'wordZ'), lost: [] })
      // edited elsewhere in the file, it stays as it is
      const long = `${md}\nlast line\n`
      expect(await appended(long, 'last line', 'Z')).toEqual({ text: long.replace('last line', 'last lineZ'), lost: [] })
    })
})

describe('what a file cannot hold rewrites its own block only', () => {
  const MD = '<!-- keep -->\n\nsee [s][r] and [t](http://e.com "T") __x__\n\n* one\n* two\n\n## Head\n\n| a |\n|---|\n| cell |\n\nlast <!-- c --> words\n\n[r]: http://e.com "R"\n'
  const untouched = (text: string, ...changed_: string[]) => {
    for (const line of MD.split('\n')) if (line && !changed_.includes(line)) expect(text.split('\n')).toContain(line)
  }
  const rows: [string, string, (d: Doc) => unknown, string, string[]][] = [
    ['an indent on a paragraph', 'indent', (d) => d.ed.indent(1, caret(d, 'see')), 'indent', []],
    ['an indent on the first item', 'indent', (d) => d.ed.indent(1, caret(d, 'one')), 'indent', []],
    ['Backspace at the start of the first item', 'back', (d) => opBackspace(d.ed, at(find(d, 'one')[0], 0)), '', ['* one']],
    ['Shift+Enter in a heading', 'break', (d) => opInsert(d.ed, at(find(d, 'Head')[0], 2), '\n', { label: 'linebreak' }), 'break', ['## Head']],
    ['Shift+Enter in a table cell (a `<br>`)', 'break', (d) => opInsert(d.ed, at(find(d, 'cell')[0], 2), '\n', { label: 'linebreak' }), '', ['| cell |']],
  ]
  for (const [name, , change, said_, lines_] of rows)
    test(name, async () => {
      const out = await changed(MD, change)
      untouched(out.text, ...lines_)
      if (said_) expect(out.lost as string[]).toContain(said_)
      expect(out.lost).not.toContain('content')
    })

  test('a picture inserted', async () => {
    const d = await open(MD)
    await inserted(d, file_(PNG2, 'x.png', 'image/png'), end(d, 'one'))
    const out = await save(MD, d)
    untouched(out.text, '* one')
    expect(out.text).toContain(PNG2)
    d.client.destroy()
  })

  test('a list made of a paragraph with a comment keeps the comment', async () => {
    const out = await changed(MD, (d) => {
      const sel = caret(d, 'last')
      d.ed.input.sel = () => sel
      d.ed.toggleList('bullet')
    })
    expect(out.text).toContain('last <!-- c --> words')
    expect(out.lost).toEqual([])
    untouched(out.text, 'last <!-- c --> words')
  })

  test('what is not kept is named with its paragraph', async () => {
    const d = await open(MD)
    d.ed.indent(1, caret(d, 'see'))
    await d.settled()
    expect(saveMarkdown(MD, d.st.blocks).lost).toEqual([{ what: 'indent', at: 'see s and t x' }])
    d.client.destroy()
  })

  test('a row added to a table in a quote loses nothing, and nothing is said', async () => {
    const md = '> | a |\n> |---|\n> | cell |\n'
    const out = await changed(md, (d) => {
      caret(d, 'cell')
      d.ed.tableOp('rowBelow')
    })
    expect(out.lost).toEqual([])
  })

  test('a cell emptied in a table without outer bars: the other lines stay', async () => {
    const out = await changed('a | b\n--|--\none | 2\nthree | 4\n', (d) => {
      const [pa] = find(d, 'one')
      opDelete(d.ed, { a: { pa, o: 0 }, f: { pa, o: 3 } })
    })
    expect(out.text.split('\n').filter((l) => l !== out.text.split('\n')[2])).toEqual(['a | b', '--|--', 'three | 4', ''])
  })
})

describe('the first block of an item, written anew', () => {
  const A = '[a](http://e.com)'
  for (const [md, want] of [
    [`- > ${A}\n`, `- > ${A}Z\n`],
    [`1. > ${A}\n2. b\n`, `1. > ${A}Z\n\n2. b\n`],
    [`- > > ${A}\n`, `- > > ${A}Z\n`],
    [`- > - ${A}\n- b\n`, `- > - ${A}Z\n- b\n`],
    [`- - > ${A}\n`, `- - > ${A}Z\n`],
    [`> - > ${A}\n`, `> - > ${A}Z\n`],
    [`- # ${A}\n`, `- # ${A}Z\n`],
  ])
    test(`typed after the link: ${JSON.stringify(md)}`, async () => {
      const out = await changed(md, (d) => {
        const [pa] = find(d, 'a')
        opInsert(d.ed, at(pa, 1), 'Z')
      })
      expect(out).toEqual({ text: want, lost: [] })
    })
})

describe('a heading that is a list item (#1764)', () => {
  const MD = '- Bread\n- Vegetables\n- Milk\n'
  type Edit = (d: Doc) => unknown
  /** the edits in the paragraphs that hold these words, one after the other; saved, it reads as the page shows it */
  const edited = async (md: string, ...edits: [string, Edit][]) => {
    const d = await open(md)
    for (const [word, edit] of edits) {
      const sel = at(find(d, word)[0], 1)
      d.ed.input.sel = () => sel
      d.ed.input.lastSel = sel
      await edit(d)
      await d.settled()
    }
    const out = await save(md, d)
    expect(unitsOfSource(out.text).units.map((u) => key(u))).toEqual(unitsOfDoc(d.st.blocks).map((u) => key(u)))
    d.client.destroy()
    return out
  }
  const h2: Edit = (d) => d.ed.applyCanon('h2')
  const normal: Edit = (d) => d.ed.applyCanon('normal')
  const bullets: Edit = (d) => d.ed.toggleList('bullet')
  const type: Edit = (d) => opInsert(d.ed, d.ed.input.sel()!, '!')

  const rows: [string, string, [string, Edit][], string][] = [
    ['an item made a heading', MD, [['Veg', h2]], '- Bread\n- ## Vegetables\n- Milk\n'],
    ['each of a numbered list goes on', '1. one\n2. two\n3. three\n', [['two', h2]], '1. one\n2. ## two\n3. three\n'],
    ['a nested one', '- Bread\n  - Rye\n- Milk\n', [['Rye', h2]], '- Bread\n  - ## Rye\n- Milk\n'],
    ['one with a task box', '- [ ] Bread\n- [x] Milk\n', [['Milk', h2]], '- [ ] Bread\n- [x] ## Milk\n'],
    ['one with a paragraph below it', '- Bread\n\n  of rye\n- Milk\n', [['Bread', h2]], '- ## Bread\n\n  of rye\n- Milk\n'],
    ['a heading made an item', 'Buy:\n\n## Vegetables\n\nToday.\n', [['Veg', bullets]], 'Buy:\n\n- ## Vegetables\n\nToday.\n'],
    ['made normal text again', '- Bread\n- ## Vegetables\n- Milk\n', [['Veg', normal]], MD],
    ['taken out of its list', '- ## Vegetables\n\nToday.\n', [['Veg', bullets]], '## Vegetables\n\nToday.\n'],
    ['text typed in it', '- Bread\n- ## Vegetables ##\n- Milk\n', [['Veg', type]], '- Bread\n- ## V!egetables ##\n- Milk\n'],
    ['text typed in one that is underlined', '- Bread\n- Vegetables\n  ---\n- Milk\n', [['Veg', type]], '- Bread\n- V!egetables\n  ---\n- Milk\n'],
  ]
  for (const [name, md, edits, text] of rows)
    test(name, async () => {
      expect(await edited(md, ...edits)).toEqual({ text, lost: [] })
    })

  test('it opens as one paragraph, with its bullet or number', () => {
    expect(markdownParas('- Bread\n- ## Vegetables\n\n  of the week\n').map((p) => [p.heading ?? 0, p.list ?? '', p.runs.map((r) => r.text).join('')])).toEqual([[0, 'bullet', 'Bread'], [2, 'bullet', 'Vegetables'], [0, '', 'of the week']])
    expect(markdownParas('1. # one\n2. two\n').map((p) => [p.heading ?? 0, p.list])).toEqual([[1, 'number'], [0, 'number']])
  })
})

describe('the look of the document', () => {
  test('a link is blue and underlined', async () => {
    const d = await open('[words](http://a.com) end\n')
    const run = find(d, 'words')[1].runs[0] as { s: { u?: string; color?: string } }
    expect([run.s.u, run.s.color?.toLowerCase()]).toEqual(['single', '#0563c1'])
    d.client.destroy()
  })

  test('a quote within a quote has its own bars and indent', async () => {
    const d = await open('> a\n> > b\n')
    const [one, two] = paragraphs(d).map(([, p]) => p.ps)
    expect(two.indL!).toBeGreaterThan(one.indL!)
    expect(two.bLeft).not.toEqual(one.bLeft)
    expect(one.bLeft!.space).toBeGreaterThan(4)
    d.client.destroy()
  })
})

describe('any file, typed into', () => {
  const TYPED = ['<', '<!--', '&copy;', '![', '[x]', '|', '`', '$', '<br>', '](', ' # ']

  test('at the start, the middle and the end of every block and beside what it holds: nothing live is added, nothing lost unseen', async () => {
    seed = 7
    const bad: string[] = []
    let edits = 0
    for (let n = 0; n < 120; n++) {
      const md = file()
      const d = await open(md)
      const all = paragraphs(d).filter(([, p]) => textOf(p).length && p.code === undefined)
      if (all.length) {
        const [pa, p] = pick(all)
        const text = textOf(p)
        // (beside what it holds: where a run begins or ends)
        const edges = p.runs.reduce<number[]>((o, r) => [...o, (o.at(-1) ?? 0) + (r.t === 'text' ? r.text.length : 1)], [])
        const where = pick([0, text.length >> 1, text.length, pick(edges)])
        const typed_ = pick(TYPED)
        opInsert(d.ed, at(pa, where), typed_)
        await d.settled()
        edits++
        const { text: out, lost } = await save(md, d)
        // (typed into a picture's words it is the same picture with other words, where the one before is no longer)
        const address = (x: string) => /^picture !\[.*(\]\(.*)$/s.exec(x)?.[1]
        const reworded = more(constructs(md), constructs(out)).map(address)
        // (a `<` typed behind a comment stands in its block of HTML, where a backslash shows: `&lt;` is how it is written)
        const escaped = text.startsWith('<!--') && typed_.includes('<')
        const added = more(constructs(out), constructs(md)).filter((x) => /^(html|tag|footnote|charref|picture) /.test(x) && !/^tag <\/?(strong|em|del|sup|sub)>/.test(x) && !(escaped && x === 'charref &lt;') && !(address(x) && reworded.includes(address(x))))
        // (typed inside what is shown as text, it is of that: said. Typed beside a drawing, it is a block of its own in
        // a file, and that is said too)
        const split = lost.includes('break') && (md.match(/```mermaid/g)?.length ?? 0) === (out.match(/```mermaid/g)?.length ?? 0)
        if (lost.includes('content') || (!lost.length && misplaced(md, d, out).length) || (added.length && !lost.length) || (!split && JSON.stringify(meaning(out)) !== JSON.stringify(held(d.st.blocks)))) bad.push(JSON.stringify([md, pa, where, typed_, out, lost, added]))
      }
      d.client.destroy()
    }
    expect(edits).toBeGreaterThan(90)
    expect(bad).toEqual([])
  }, 120_000)
})

describe('the blocks of a document', () => {
  test('a file with nothing in it, and one that is all front matter', async () => {
    for (const md of ['', '\n', '---\ntitle: x\n---\n', '\uFEFF']) {
      const d = await open(md)
      expect(await save(md, d)).toEqual({ text: md, lost: [] })
      const [pa] = paragraphs(d)[0] ?? []
      if (pa !== undefined) {
        opInsert(d.ed, at(pa, 0), 'new')
        const out = await save(md, d)
        expect(out.text).toContain('new')
        if (md.includes('title')) expect(out.text).toStartWith('---\ntitle: x\n---\n')
      }
      d.client.destroy()
    }
  })
})

// ---------------------------------------------------------------- what Save writes is what the page shows

/** the file saved after `change`: its bytes and what is named */
async function after(md: string, change: (d: Doc) => unknown) {
  const d = await open(md)
  await change(d)
  await d.settled()
  const out = await save(md, d)
  d.client.destroy()
  return out
}
/** the paragraph that is `word` selected whole, for the operations that take the selection from the view */
const whole = (d: Doc, word: string) => {
  const [pa, p] = find(d, word)
  const sel = { a: { pa, o: 0 }, f: { pa, o: textOf(p).length } }
  d.ed.input.sel = () => sel
  d.ed.input.lastSel = sel
  return sel
}
/** `part` of the paragraph that holds `word` selected */
const part = (d: Doc, word: string, from: string, to = from) => {
  const [pa, p] = find(d, word)
  const sel = { a: { pa, o: textOf(p).indexOf(from) }, f: { pa, o: textOf(p).indexOf(to) + to.length } }
  d.ed.input.sel = () => sel
  d.ed.input.lastSel = sel
  return sel
}

describe('a rule is never the first line of a file that had no front matter (#1273)', () => {
  const MD = '# Draft\n\n---\n\nFirst.\n\n---\n\nThank you.\n'
  test('the title above it deleted: the rule is written *** and all is read back', async () => {
    const out = await after(MD, (d) => opDelete(d.ed, whole(d, 'Draft')))
    expect(out).toEqual({ text: '***\n\nFirst.\n\n---\n\nThank you.\n', lost: [] })
    expect(shown(out.text)).toEqual(['rule', 'p First.', 'rule', 'p Thank you.'])
  })
  test('a file with front matter keeps it, and its rule', async () => {
    const out = await after(`---\nt: 1\n---\n\n${MD}`, (d) => opDelete(d.ed, whole(d, 'Draft')))
    expect(out).toEqual({ text: '---\nt: 1\n---\n\n---\n\nFirst.\n\n---\n\nThank you.\n', lost: [] })
  })
})

describe('a file that begins with a rule (#1662)', () => {
  const MD = '---\n\n# Weekly report\n\nThe hall is open.\n\n---\n\n# Details\n'
  test('it is front matter only with a key right below it, and YAML below that; else all of it shows', () => {
    expect(shown(MD)).toEqual(['rule', 'h1 Weekly report', 'p The hall is open.', 'rule', 'h1 Details'])
    expect(shown(MD.replace('---\n\n#', '---\n\n...\n\n#'))).toEqual(['rule', 'p ...', 'h1 Weekly report', 'p The hall is open.', 'rule', 'h1 Details'])
    expect(shown(MD.replace('\n\n---\n\n# D', '\n\n...\n\n# D'))).toEqual(['rule', 'h1 Weekly report', 'p The hall is open.', 'p ...', 'h1 Details'])
    // no blank line, and no key of YAML in the first line that is no comment
    for (const text of ['Weekly report', 'Weekly report\nNote: the hall is open.', '# Weekly report', '# Weekly report\n\nIt is open.', '- time: 10 h', '* time: 10 h', '1. time: 10 h', '**Note**: open', '> note: open', '[a]: http://b.c', '`a`: b', 'http://a.b/c', '10:30 the hall opens', '![a](b): c', 'Note: the hall is open.\n\nCome and see.', 'Agenda:\n\n# Budget\n\nThe hall.', 'To: Ann\nFrom: Bo\n\nHi Ann,\n\nthe hall is open.', 'Open: "now', 'Hours: |\n  10 h\nand later', '| a: b |\n| - |'])
      expect([text, shown(`---\n${text}\n---\n\nEnd.\n`).length > 1]).toEqual([text, true])
  })

  test('front matter stays front matter', () => {
    for (const yaml of ['title: x', 'title:', 'title: x\n\nauthor: y', 'tags:\n  - a\n  - b', 'tags:\n- a\n- b', '# a comment\ntitle: x', '# a comment\n\ntitle: x', '"my title": x', "'my title': x", 'my title: x', ' title: x', 'title:\tx', '{ title: x }', '{"title": "x"}', 'a.b-c_d: |\n  text\n\n  more', '<<: *all', '{\n  title: x\n}', '{\n"title": "x"\n}', 'title: "x\ny"\ntags: [a,\nb]', "title: 'it''s \n\nopen'", 'title: >-\n  "x\n  y: [\n\n  # z\ntags: [a]', 'title: x\n  "y\ntags:\n  - "a: b"', 'title: it\'s [\ntags: "a" # "b', 'über: x', '日付: x', '2026: x', 'title : x', '$schema: x', ''])
      for (const end of ['---', '...', '--- '])
        for (const eol of ['\n', '\r\n']) expect([yaml, end, shown(`---\n${yaml ? `${yaml}\n` : ''}${end}\n\n# Head\n`.replaceAll('\n', eol))]).toEqual([yaml, end, ['h1 Head']])
    expect(shown('\uFEFF---\ntitle: x\n---\n\n# Head\n')).toEqual(['h1 Head'])
  })

  test('an edit keeps the rule as it is written; *** where what is typed would make a key of the line below it', async () => {
    expect(await after(MD, (d) => opInsert(d.ed, at(find(d, 'hall')[0], 0), 'Yes. '))).toEqual({ text: MD.replace('The', 'Yes. The'), lost: [] })
    const out = await after('---\nWeekly report\n---\n\nEnd.\n', (d) => opInsert(d.ed, at(find(d, 'Weekly')[0], 6), ':'))
    expect(out).toEqual({ text: '***\nWeekly: report\n---\n\nEnd.\n', lost: [] })
    expect(shown(out.text)).toEqual(['rule', 'h2 Weekly: report', 'p End.'])
  })
})

describe('marks whose signs run together (#1368)', () => {
  const rows: [string, string, string, string][] = [
    ['bold that ends inside italic', 'Please see *the report* today.\n', 'see', 'Please <strong>see *the rep*</strong>*ort* today.\n'],
    ['the same in a table', '| a |\n|---|\n| Please see *the report* today. |\n', 'see', '| a |\n|---|\n| Please <strong>see *the rep*</strong>*ort* today. |\n'],
  ]
  for (const [name, md, word, want] of rows)
    test(name, async () => {
      expect(await after(md, (d) => (part(d, word, 'see', 'rep'), d.ed.toggle('b')))).toEqual({ text: want, lost: [] })
    })
})

describe('a table put into a list item belongs to it (#1357)', () => {
  const MD = '- Venue\n  - Rooms\n    - Book the *main* hall\n  - Catering\n'
  const TABLE = (indent: string) => ['| | |', '| --- | --- |', '| | |'].map((l) => indent + l).join('\n')
  for (const [word, want] of [
    ['Rooms', `- Venue\n  - Rooms\n\n${TABLE('    ')}\n\n    - Book the *main* hall\n  - Catering\n`],
    ['Venue', `- Venue\n\n${TABLE('  ')}\n\n  - Rooms\n    - Book the *main* hall\n  - Catering\n`],
  ])
    test(`after ${word}: the items below stay the list they were`, async () => {
      const out = await after(MD, (d) => (part(d, word, word), d.ed.insertTable(2, 2)))
      expect(out).toEqual({ text: want, lost: [] })
      expect(shown(out.text).filter((x) => x.startsWith('code'))).toEqual([])
    })
})

describe('the lines of a paragraph stay as they were (#1408)', () => {
  const MD = 'Chairs are delivered in two days\nin the city and in three days\nin other towns.\n'
  test('a mark added', async () => {
    expect(await after(MD, (d) => (part(d, 'Chairs', 'two days'), d.ed.toggle('b')))).toEqual({ text: MD.replace('two days', '**two days**'), lost: [] })
  })
  test('a mark over a line’s end, in a quote and in an item', async () => {
    for (const lead of [['> ', '> '], ['- ', '  ']]) {
      const md = `${lead[0]}one two\n${lead[1]}three four\n`
      expect(await after(md, (d) => (part(d, 'one', 'two', 'three'), d.ed.toggle('b')))).toEqual({ text: `${lead[0]}one **two\n${lead[1]}three** four\n`, lost: [] })
    }
  })
})

describe('a formula on lines of its own keeps them (#1409)', () => {
  const MD = '$$\nE = mc^2\n$$\n\nAfter the formula.\n'
  test('the text after it joined to it', async () => {
    const out = await after(MD, (d) => opBackspace(d.ed, at(find(d, 'After')[0], 0)))
    expect(out).toEqual({ text: '$$\nE = mc^2\n$$\nAfter the formula.\n', lost: [] })
  })
  test('HTML joined to it stays behind it: on a line of its own it would be a block', async () => {
    // (a tag with no end stays as typed; at the start of a line one may begin a block of HTML)
    for (const [html, word] of [['<b c="d"> text', '<b c="d">'], ['<span> text', '<span>']]) {
      const md = `$$\nE\n$$\n\n${html}\n\nlast\n`
      expect(await after(md, (d) => opBackspace(d.ed, at(find(d, word)[0], 0)))).toEqual({ text: `$$\nE\n$$${html}\n\nlast\n`, lost: [] })
    }
  })
  test('with a CRLF file', async () => {
    const out = await after(MD.replace(/\n/g, '\r\n'), (d) => opBackspace(d.ed, at(find(d, 'After')[0], 0)))
    expect(out.text).toBe('$$\r\nE = mc^2\r\n$$\r\nAfter the formula.\r\n')
  })
  test('lines of the formula that look like a list are left alone', async () => {
    const md = 'a $$\n- x\n+ y\n$$ b\n'
    expect(await after(md, (d) => (part(d, 'a', 'a'), d.ed.toggle('b')))).toEqual({ text: md.replace('a', '**a**'), lost: [] })
  })
  test('in a heading or a cell, where there is one line, it is written on one', async () => {
    const out = await after('## Head\n\n$$\nE\n$$\n', (d) => {
      const [pa] = find(d, 'Head')
      opBackspace(d.ed, at(String(Number(pa) + 1), 0))
    })
    expect(out).toEqual({ text: '## Head$$E$$\n', lost: [] })
  })
})

describe('what a file cannot say is named, what it can is written (#1366)', () => {
  const MD = '```\nrun --force now\n```\n\n| Book | n |\n|---|---|\n| a | b |\n\n---\n\ntail\n'
  const cases: [string, (d: Doc) => unknown][] = [
    ['bold in a code block', (d) => (part(d, 'run', '--force'), d.ed.toggle('b'))],
    ['color in a code block', (d) => (part(d, 'run', '--force'), d.ed.setColor('#ff0000'))],
    ['a link in a code block', async (d) => d.ed.setLink('https://a.example', part(d, 'run', '--force'))],
    ['a cell color', (d) => (whole(d, 'a'), d.ed.setCellShade('#ff0000'))],
    ['cell borders', (d) => (whole(d, 'a'), d.ed.setCellBorders('none'))],
    ['the vertical alignment of a cell', (d) => (whole(d, 'a'), d.ed.setCellVAlign('middle'))],
    ['column widths', (d) => d.ed.setColumnWidths(d.st.blocks.findIndex((b) => b.t === 'tbl'), [300, 168])],
    ['bold taken off a header cell', (d) => (whole(d, 'Book'), d.ed.toggle('b'))],
  ]
  for (const [name, change] of cases)
    test(`named: ${name}`, async () => {
      expect(await after(MD, change)).toEqual({ text: MD, lost: ['format'] })
    })
  test('a table that looks as one just put in: nothing is said of its lines, set again or not', async () => {
    const out = await after(
      'one\n',
      async (d) => {
        whole(d, 'one')
        d.ed.insertTable(2, 2)
        await d.settled()
        const cells = { a: { pa: '1.0.0.0', o: 0 }, f: { pa: '1.1.1.0', o: 0 } }
        d.ed.input.sel = () => cells
        d.ed.input.lastSel = cells
        await d.ed.setCellBorders('all')
      },
    )
    expect(out.lost).toEqual([])
  })
  // (Markdown aligns whole columns: the column is centered, which is said)
  test('named: one cell centered', async () => {
    expect(await after(MD, (d) => (whole(d, 'a'), d.ed.setPara({ align: 'center' }, { align: 'center' })))).toEqual({ text: MD.replace('|---|---|', '| :---: | --- |'), lost: ['format'] })
  })
  test('text typed on a rule: the text, and the rule under it', async () => {
    const out = await after(MD, (d) => opInsert(d.ed, at(paragraphs(d).find(([, p]) => p.ps.bBottom)![0], 0), 'Break'))
    expect(out).toEqual({ text: MD.replace('---\n\ntail', 'Break\n\n---\n\ntail'), lost: [] })
  })
  test('Backspace after a rule takes it away, as any empty line: on the page, and in the file', async () => {
    const out = await after(MD, (d) => {
      opBackspace(d.ed, at(find(d, 'tail')[0], 0))
      expect(paragraphs(d).filter(([, p]) => p.ps.bBottom)).toEqual([])
    })
    expect(out).toEqual({ text: MD.replace('---\n\ntail', 'tail'), lost: [] })
  })
})

describe('HTML edited that reads as the page shows it is no loss (#1411)', () => {
  // (a tag with no end is shown as typed, and edited as text)
  for (const [md, word, from, to] of [
    ['See <a href="https://example.com/v1"> the page for files.\n', 'See', 'v1', 'v2'],
    ['See <kbd data-k="old"> the keys.\n', 'See', 'old', 'new'],
  ])
    test(from, async () => {
      const out = await after(md, (d) => {
        const sel = part(d, word, from)
        opInsert(d.ed, sel, to)
      })
      expect(out).toEqual({ text: md.replace(from, to), lost: [] })
    })
})

describe('beside what was changed', () => {
  test('a nested empty item right under an item does not make a heading of it', async () => {
    const out = await after('- one\n  - two\n', async (d) => {
      const [pa] = find(d, 'two')
      opDelete(d.ed, { a: { pa, o: 0 }, f: { pa, o: 3 } })
    })
    expect(out).toEqual({ text: '- one\n\n  - \n', lost: [] })
  })
  test('under an item that is empty too it stays in it: a blank line would end that one', async () => {
    const empty = (d: Doc, word: string) => {
      const [pa] = find(d, word)
      opDelete(d.ed, { a: { pa, o: 0 }, f: { pa, o: word.length } })
    }
    expect(await after('- xx\n  - yy\n- zz\n', (d) => (empty(d, 'xx'), empty(d, 'yy')))).toEqual({ text: '- \n  - \n- zz\n', lost: [] })
    expect(await after('1. xx\n\n   2. bb\n   3. cc\n', (d) => empty(d, 'xx'))).toEqual({ text: '1.\n   2. bb\n   3. cc\n', lost: [] })
  })
})
