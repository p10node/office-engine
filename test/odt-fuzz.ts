/**
 * Random edits of random .odt files, saved as .odt. A document is put together from pieces of every kind (tables with
 * rows that repeat, comments, pictures, sections, marks, lists, declarations of namespaces, styles that show other
 * letters), edited a few times and saved. What is asked of the saved file does not come from the writer: its XML is
 * sound, it shows what the Word document of the same edits shows, what is not shown is still there, and undoing
 * everything gives the bytes of the file.
 *
 *   bun test/odt-fuzz.ts 5000 1        5,000 files, from seed 1
 *   bun test/odt-fuzz.ts 1 17 xml      the file of seed 17, with what was saved
 */
import type { Block, Inline, Paragraph, Table } from '../src/core/docx/types'
import { getAttr, isNode, parseRaw, type RChild, type RNode } from '../src/core/raw'
import { opBackspace, opDelete, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { AUTO, odtFile, PNG, RICH, STYLES } from './odt-builder'
import { bytesOf, clients, type Doc, open, plain, sound, zipOf } from './odt-check'

type Random = (n: number) => number
const random = (seed: number): Random => (n) => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) % n
}

// ---------------------------------------------------------------- documents

const P = (x: string, s = 'Standard') => `<text:p text:style-name="${s}">${x}</text:p>`
const OOO = 'xmlns:officeooo="http://openoffice.org/2009/office"'

const LOOKS = `<style:style style:name="Up" style:family="text"><style:text-properties fo:text-transform="capitalize"/></style:style>
<style:style style:name="Low" style:family="text"><style:text-properties fo:text-transform="lowercase"/></style:style>
<style:style style:name="PUp" style:family="paragraph" style:parent-style-name="Fancy"><style:text-properties fo:text-transform="uppercase"/></style:style>
<style:style style:name="PRel" style:family="paragraph" style:parent-style-name="Rel"><style:text-properties fo:font-size="50%"/></style:style>
<style:style style:name="PA" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:break-after="page"/></style:style>
<style:style style:name="PF" style:family="paragraph" style:parent-style-name="Fancy"><style:paragraph-properties fo:margin-left="0.5in"/></style:style>`
const FANCY = '<style:style style:name="Fancy" style:family="paragraph" style:parent-style-name="Text_20_body"><style:paragraph-properties fo:text-align="center" fo:margin-top="5pt" fo:line-height="150%"/><style:text-properties fo:color="#ff0000" fo:font-size="20pt" fo:font-weight="bold" fo:font-style="italic" fo:font-family="Arial" style:text-underline-style="solid" fo:background-color="#ffff00"/></style:style><style:style style:name="Rel" style:family="paragraph" style:parent-style-name="Fancy"><style:text-properties fo:font-size="150%"/></style:style>'

/** the pieces of one document: each has names and ids of its own, and text that tells it from the others */
function pieces(rnd: Random) {
  let n = 0
  const note = (name: string, text: string, done: boolean) =>
    `<office:annotation${name ? ` office:name="${name}"` : ''} xml:id="an${++n}"${done ? ' loext:resolved="true"' : ''}><dc:creator>Bob</dc:creator><dc:date>2026-02-03T04:05:06</dc:date>${P(text)}${rnd(3) ? '' : P('second line')}</office:annotation>`
  const point = () => note('', `Point ${++n}`, !rnd(3))
  const ranged = (x: string) => {
    const name = `cm${++n}`
    // (a word of its own: what is marked around a note alone does not outlast an edit in the editor)
    return `${note(name, `Note ${n}`, !rnd(3))}w${x}<office:annotation-end office:name="${name}"/>`
  }
  const picture = (anchor: string) =>
    `<draw:frame draw:name="Pic${++n}" xml:id="pic${n}" text:anchor-type="${anchor}"${anchor === 'page' ? ' text:anchor-page-number="1"' : ''} svg:x="1in" svg:y="1in" svg:width="1in" svg:height="0.5in"><draw:image xlink:href="Pictures/${rnd(2) ? 'a' : 'b'}.png" xlink:type="simple"/><svg:desc>pic ${n}</svg:desc></draw:frame>`
  const marks = [
    (x: string) => `<text:toc-mark-start text:id="TM${++n}" text:outline-level="1"/>${x}<text:toc-mark-end text:id="TM${n}"/>`,
    (x: string) => `<text:bookmark-start text:name="bm${++n}"/>${x}<text:bookmark-end text:name="bm${n}"/>`,
    (x: string) => `<text:reference-mark-start text:name="rm${++n}"/>${x}<text:reference-mark-end text:name="rm${n}"/>`,
  ]
  const words = () => ['some words', 'ABcd eF', 'x', 'two  spaces', 'a &amp; b', 'mcDonald and iPhone'][rnd(6)]
  const inline = (deep = 0): string => {
    const more = () => (deep < 2 ? inline(deep + 1) : words())
    switch (rnd(17)) {
      case 0: return `<text:span xml:id="sp${++n}" text:style-name="${['T1', 'T2', 'T3'][rnd(3)]}">${more()}</text:span>`
      case 1: return `<text:span text:style-name="${rnd(2) ? 'Up' : 'Low'}">${words()} heLLo ABBA</text:span>`
      case 2: return `<text:span ${OOO} officeooo:rsid="00${++n}">${more()}</text:span>`
      case 3: return ranged(more())
      case 4: return point()
      case 5: return `<text:meta xml:id="me${++n}">in ${rnd(2) ? ranged(words()) : `${point()}${words()}`} meta</text:meta>`
      case 6: return picture(['as-char', 'paragraph', 'char'][rnd(3)])
      case 7: return marks[rnd(3)](more())
      case 8: return `<text:a xml:id="li${++n}" xlink:type="simple" xlink:href="https://example.com/${n}">${words()}</text:a>`
      case 9: return `<text:note xml:id="no${++n}" text:id="ftn${n}" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body>${P('foot')}</text:note-body></text:note>`
      case 10: return '<text:page-number text:select-page="current">1</text:page-number>'
      case 11: return `<text:bookmark text:name="pt${++n}"/>`
      case 12: return rnd(2) ? '<text:line-break/>' : '<text:tab/>'
      case 13: return `<draw:g text:anchor-type="as-char" draw:name="G${++n}">${picture('as-char')}<draw:line svg:x1="0in" svg:y1="0in" svg:x2="1in" svg:y2="1in"/>${picture('as-char')}</draw:g>`
      default: return words()
    }
  }
  const text = (style = ['Standard', 'Text_20_body', 'P4', 'Fancy', 'PF', 'PUp', 'Rel', 'PRel', 'PA', 'Standard'][rnd(10)]) => {
    const p = P(`t${++n} ${Array.from({ length: 1 + rnd(3) }, () => inline()).join(' ')}`, style)
    // (declared here for all that is in it)
    return rnd(6) ? p : `<text:p ${OOO} officeooo:paragraph-rsid="00${n}" ${p.slice('<text:p '.length, -'</text:p>'.length)}<text:span officeooo:rsid="00${n}">own</text:span></text:p>`
  }
  const section = (deep: number) => `<text:section xml:id="se${++n}" text:style-name="Sect2" text:name="S${n}">${blocks(1 + rnd(2), deep)}</text:section>`
  const list = () => {
    const [style, p] = rnd(2) ? ['L1', 'P2'] : ['L2', 'P3']
    const item = (x: string) => `<text:list-item>${x}</text:list-item>`
    const items = Array.from({ length: 1 + rnd(3) }, () => item(text(p) + (rnd(4) ? '' : `<text:list>${item(text(p))}</text:list>`)))
    return `<text:list xml:id="l${++n}" text:style-name="${style}">${items.join('')}</text:list>`
  }
  const times = (what: string) => (rnd(5) ? '' : ` table:number-${what}-repeated="2"`)
  const cell = (deep: number, attrs = '') => {
    if (!rnd(3)) return `<table:table-cell xml:id="ce${++n}"${attrs} table:formula="of:F${n}" office:value-type="float" office:value="${n}">${P(`${n}`)}</table:table-cell>`
    const own = rnd(6) ? '' : rnd(2) ? point() : picture('page')
    return `<table:table-cell xml:id="ce${++n}" table:style-name="Table1.A1"${attrs} office:value-type="string">${own}${blocks(1 + rnd(2), deep)}</table:table-cell>`
  }
  const table = (deep: number) => {
    const cols = 1 + rnd(3)
    const rows = Array.from({ length: 1 + rnd(3) }, () => {
      const cells: string[] = []
      for (let c = 0; c < cols; ) {
        const two = c + 1 < cols
        const how = two ? rnd(7) : 6
        cells.push(how === 0 ? `${cell(deep, ' table:number-columns-spanned="2"')}${'<table:covered-table-cell/>'.repeat(rnd(5) ? 1 : 3)}` : cell(deep, how === 1 ? ' table:number-columns-repeated="2"' : ''))
        c += how < 2 ? 2 : 1
      }
      return `<table:table-row${times('rows')}>${cells.join('')}</table:table-row>`
    })
    const head = rnd(4) ? '' : `<table:table-header-rows>${rows.shift()}</table:table-header-rows>`
    return `<table:table xml:id="ta${++n}" table:name="T${n}" table:style-name="Table1"><table:table-column table:style-name="Table1.A" table:number-columns-repeated="${cols}"/>${head}${rows.join('')}</table:table>${deep ? text() : ''}`
  }
  const block = (deep: number): string => {
    const k = rnd(deep ? 8 : 12)
    if (k === 0 && deep < 2) return section(deep + 1)
    if (k === 1) return list()
    if (deep ? k === 2 && deep < 2 : k > 7) return table(deep + 1)
    if (k === 3) return P('')
    return text()
  }
  const blocks = (count: number, deep = 0) => Array.from({ length: count }, () => block(deep)).join('')
  return { blocks, picture }
}

const PICTURES = { 'Pictures/a.png': PNG, 'Pictures/b.png': new Uint8Array([...PNG, 1]) }

function document(rnd: Random): Promise<Blob> {
  if (!rnd(12)) return odtFile({ ...RICH, styles: STYLES.replace('<style:style style:name="Emphasis"', `${FANCY}$&`) })
  const { blocks, picture } = pieces(rnd)
  const page = rnd(4) ? '' : picture('page')
  return odtFile({ body: `${page}${P('first')}${blocks(1 + rnd(4))}${P('last')}`, auto: AUTO + LOOKS, styles: STYLES.replace('<style:style style:name="Emphasis"', `${FANCY}$&`), files: PICTURES })
}

// ---------------------------------------------------------------- edits

class Clipboard {
  d = new Map<string, string>()
  files = []
  setData(t: string, v: string) {
    this.d.set(t, v)
  }
  getData(t: string) {
    return this.d.get(t) ?? ''
  }
  get types() {
    return [...this.d.keys()]
  }
}

/** the places of the paragraphs, those of cells too */
const places = (blocks: Block[]) =>
  blocks.flatMap((b, i) => (b.t === 'p' ? [String(i)] : b.t === 'tbl' ? b.rows.flatMap((r, a) => r.cells.flatMap((c, q) => c.blocks.flatMap((x, z) => (x.t === 'p' ? [`${i}.${a}.${q}.${z}`] : [])))) : []))
const length = (p: Paragraph) => p.runs.reduce((n, r) => n + (r.t === 'text' ? r.text.length : 1), 0)

/** edits that take nothing away, but for the formula of a cell that is typed in */
const GENTLE = new Set(['insert', 'bold', 'size', 'color', 'font', 'highlight', 'align', 'shade', 'valign', 'borders', 'widths', 'alt', 'resize', 'comment', 'resolve', 'reply', 'restyle', 'updateStyle'])
/** edits that `undo` does not know of, or takes back in other words (a style that says what it would have anyway) */
const NO_UNDO = new Set(['comment', 'resolve', 'reply', 'uncomment', 'newcomment', 'restyle', 'updateStyle'])

function edits(d: Doc, rnd: Random, state: { clip?: Clipboard; ids: number }) {
  const { ed, st, client } = d
  const all = places(st.blocks)
  const j = rnd(all.length)
  const pa = all[j]
  // (a picture of the page stands before all else of its paragraph)
  const start = (p: string) => (ed.para(p)!.runs[0]?.t === 'img' ? 1 : 0)
  const o = start(pa) + rnd(length(ed.para(pa)!) + 1 - start(pa))
  const caret = { a: { pa, o }, f: { pa, o } }
  let sel = { a: { pa, o }, f: { pa, o: Math.min(length(ed.para(pa)!), o + rnd(9)) } }
  const next = all[j + 1]
  const beside = (a: string, b: string) => a.split('.').slice(0, -1).join() === b.split('.').slice(0, -1).join()
  if (next && !rnd(4) && beside(pa, next)) sel = { a: { pa, o }, f: { pa: next, o: rnd(length(ed.para(next)!) + 1) } }
  if (!rnd(6)) sel = { a: { pa, o: start(pa) }, f: { pa, o: length(ed.para(pa)!) } }
  ed.input.lastSel = sel
  const table = pa.includes('.') ? (st.blocks[Number(pa.split('.')[0])] as Table) : undefined
  /** selects a picture in the document, if there is one */
  const pic = () => {
    const at = all.flatMap((x) => {
      let k = 0
      return ed.para(x)!.runs.flatMap((r) => ((k += r.t === 'text' ? r.text.length : 1), r.t === 'img' ? [{ a: { pa: x, o: k - 1 }, f: { pa: x, o: k } }] : []))
    })
    return at.length ? (ed.input.lastSel = at[rnd(at.length)]) : undefined
  }
  const image = async (n: number) => ({ ...(await client.call('docx.image', new Uint8Array([...PNG, 7, n]).buffer, 'png')) })
  const comments = () => client.call('comments.list')
  const some = async () => (await comments().then((l) => l[rnd(l.length || 1)])) as Awaited<ReturnType<typeof comments>>[number] | undefined
  const paste = async () => {
    if (!state.clip) return
    ed.pasteRich(caret, state.clip as unknown as DataTransfer)
    await Bun.sleep(15)
  }
  const copy = (s = sel, cut = false) => void ed.copy(s, (state.clip = new Clipboard()) as unknown as DataTransfer, cut)
  const list: [string, () => unknown][] = [
    ['insert', () => opInsert(ed, caret, ['Xy z', 'q', 'B', '7', ' '][rnd(5)])],
    ['insert', () => opInsert(ed, { a: { pa, o: start(pa) }, f: { pa, o: start(pa) } }, 'aB')],
    ['delete', () => opDelete(ed, sel)],
    ['enter', () => opEnter(ed, caret)],
    ['back0', () => opBackspace(ed, { a: { pa, o: 0 }, f: { pa, o: 0 } })],
    ['bold', () => ed.toggle('b')],
    ['size', () => ed.setSize([12, 20][rnd(2)])],
    ['color', () => ed.setColor('#00ff00')],
    ['font', () => ed.setFont('Courier New')],
    ['highlight', () => ed.setHighlight(rnd(2) ? '#ffff00' : null)],
    ['clear', () => ed.clearFormat()],
    ['align', () => ed.setPara({ align: 'right' }, { align: 'right' }, sel)],
    ['number', () => ed.toggleList('number')],
    ['bullet', () => ed.toggleList('bullet')],
    ['indent', () => ed.indent(1, sel)],
    ['outdent', () => ed.indent(-1, sel)],
    ['h1', () => ed.applyCanon('h1')],
    ['h3', () => ed.applyCanon('h3')],
    ['normal', () => ed.applyCanon('normal')],
    ['link', () => ed.setLink('https://example.com/x', sel)],
    ['unlink', () => ed.setLink(null, sel)],
    ['pagebreak', () => ed.insertPageBreak()],
    ['table', () => !table && ed.insertTable(2, 2)],
    ['restyle', async () => {
      const sid = ed.para(pa)!.sid
      const looks = [{ color: null }, { sz: 12, color: null, b: null }, { b: true, color: '#0000ff' }, { align: 'left', before: 0, u: null }, { font: null, i: null }] as const
      if (sid) ed.styled(await client.call('docx.styleSet', sid, looks[rnd(looks.length)]))
    }],
    ['updateStyle', () => ed.para(pa)!.sid && ed.updateStyle(ed.para(pa)!.sid!)],
    ['resize', () => pic() && ed.resizeImage([0.5, 2][rnd(2)])],
    ['alt', () => pic() && ed.setAltText('other text')],
    ['delpic', () => pic() && ed.deleteSelection()],
    ['replacepic', async () => {
      const at = pic()
      if (!at) return
      const { rid, path } = await image(rnd(3))
      const p = ed.para(at.a.pa)!
      let k = 0
      ed.replace([at.a.pa], [ed.withRuns(p, p.runs.map((r) => ((k += r.t === 'text' ? r.text.length : 1), r.t === 'img' && k === at.f.o ? { ...r, target: path, rid, repl: true, resized: true } : r)) as never)], at, { label: 'image' })
    }],
    ['copypic', () => pic() && copy(ed.input.lastSel!)],
    ['newpic', async () => {
      const { rid, path } = await image(rnd(3))
      opInsertRuns(ed, caret, [[{ t: 'img', target: path, w: 30, h: 20, rid } as Inline]] as never, { label: 'image' })
    }],
    ['copy', () => copy()],
    ['copyall', () => ed.all() && copy(ed.all()!)],
    ['cut', () => copy(sel, true)],
    ['paste', paste],
    ['paste', paste],
    ['comment', async () => {
      const c = await some()
      if (c) await client.call('comments.set', c.id, { ...c, text: `Changed ${++state.ids}` })
    }],
    ['resolve', async () => {
      const c = await some()
      if (c && !c.parent) await client.call('comments.set', c.id, { ...c, done: !c.done })
    }],
    ['reply', async () => {
      const c = await some()
      const id = `30000${100 + ++state.ids}`
      if (c && !c.parent) await client.call('comments.set', id, { id, parent: c.id, author: { name: 'Z' }, time: '2026-03-04T05:06:07Z', text: `Reply ${state.ids}` })
    }],
    ['uncomment', async () => {
      const c = await some()
      if (c) await client.call('comments.set', c.id, null)
    }],
    ['newcomment', async () => {
      const id = `20000${100 + ++state.ids}`
      const r = ed.commentRange(sel)
      if (!r) return
      await client.call('comments.set', id, { id, author: { name: 'Z' }, time: '2026-03-04T05:06:07Z', text: `New ${state.ids}` })
      ed.markComment(id, r)
    }],
    ['undo', () => ed.undo()],
    ['redo', () => ed.redo()],
  ]
  const ofTables: typeof list = [
    ...(['rowBelow', 'rowAbove', 'colLeft', 'colRight', 'delRow', 'delCol'] as const).map((x): (typeof list)[number] => [x, () => ed.tableOp(x)]),
    ['shade', () => ed.setCellShade('#00ff00')],
    ['borders', () => ed.setCellBorders('all')],
    ['valign', () => ed.setCellVAlign('middle')],
    ['widths', () => ed.setColumnWidths(Number(pa.split('.')[0]), table!.cols.map((w, i) => (i ? w : w / 2)))],
    ['unmerge', () => ed.unmergeCell()],
    ['merge', () => {
      const [x, r, c] = pa.split('.').map(Number)
      const right = table!.rows[r].cells[c + 1]
      const q = right?.blocks.findIndex((y) => y.t === 'p') ?? -1
      if (q < 0) return
      ed.input.lastSel = { a: { pa, o: 0 }, f: { pa: `${x}.${r}.${c + 1}.${q}`, o: 0 } }
      ed.mergeCells()
    }],
    // (a new row with what the one above it shows, typed: it looks as the one that was worked out)
    ['same', async () => {
      const [x, r, c] = pa.split('.').map(Number)
      const said = ed.para(`${x}.${r}.${c}.0`)?.runs.map((q) => (q.t === 'text' ? q.text : '')).join('')
      ed.tableOp('rowBelow')
      await d.settle()
      const to = { pa: `${x}.${r + 1}.${c}.0`, o: 0 }
      if (said && ed.para(to.pa) && !length(ed.para(to.pa)!)) opInsert(ed, { a: to, f: to }, said)
    }],
    ['clearcell', () => opDelete(ed, { a: { pa, o: 0 }, f: { pa, o: length(ed.para(pa)!) } })],
  ]
  const from = table && rnd(2) ? ofTables : list
  const [name, run] = from[rnd(from.length)]
  return { name, run, at: `${name}@${sel.a.pa}:${sel.a.o}-${sel.f.pa === sel.a.pa ? '' : `${sel.f.pa}:`}${sel.f.o}` }
}

// ---------------------------------------------------------------- what is looked at

const saying = async (d: Doc) => (await d.client.call('comments.list')).map((c) => [c.id, `${c.author.name}: ${c.text}${c.done ? ' (done)' : ''}`, !!c.parent] as const)

const isPage = (r: Inline) => r.t === 'img' && r.fl?.vRel === 'page'
/**
 * The blocks of a cell with the pictures that stand on the page in a paragraph before all others: the file has them
 * beside its paragraphs, and what is said of the paragraph that shows them says nothing. Nor does an empty one of no
 * look, left where such a picture was deleted.
 */
function apart(blocks: Block[]): Block[] {
  const pictures = blocks.flatMap((b) => (b.t === 'p' ? b.runs.filter(isPage) : []))
  const rest = blocks.map((b) => (b.t === 'p' && b.runs.some(isPage) ? { ...b, runs: b.runs.filter((r) => !isPage(r)) } : b))
  const none = (b: Block, i: number) => b.t === 'p' && !b.runs.length && !b.marker && (rest[i] !== blocks[i] || (b.sid === 'Normal' && !b.ps.align))
  return [...(pictures.length ? [{ t: 'p', ps: {}, runs: pictures } as Paragraph] : []), ...rest.filter((b, i) => !none(b, i))]
}
/** (a page break before a table is in one of its paragraphs: which one does not matter) */
const breaks = (b: Block): boolean => (b.t === 'p' ? !!b.ps.pageBreakBefore : b.t === 'tbl' && b.rows.some((r) => r.cells.some((c) => c.blocks.some(breaks))))
const settled = (b: Block): Block => (b.t === 'tbl' ? { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, borders: Object.fromEntries(Object.entries(c.borders).filter(([, x]) => x !== 'none')), blocks: apart(c.blocks).map(settled).map((x) => (x.t === 'p' ? { ...x, ps: { ...x.ps, pageBreakBefore: undefined } } : x)) })) })) } : b)

/** what a document shows, a line for each block: text, looks, pictures by their bytes, comments by what they say (`but`: those left out) */
async function shown(d: Doc, but: Set<string>): Promise<string[]> {
  const zip = await zipOf(await d.client.call('save', 'docx'))
  const pictures = new Map<string, string>()
  for (const e of zip.list()) if (/^word\/media\//.test(e.name)) pictures.set(e.name, Bun.hash(await zip.bytes(e.name)).toString(36))
  const said = new Map((await saying(d)).map(([id, text]) => [id, text]))
  const on = (ids: string[] = []) => ids.map((id) => said.get(id) ?? '?').filter((x) => !but.has(x)).sort()
  const more = (b: Block): unknown => {
    if (b.t === 'tbl') return [b.cols.map(Math.round), b.rows.map((r) => [!!r.header, r.cells.map((c) => [c.vAlign ?? 'top', c.blocks.map(more)])])]
    if (b.t !== 'p') return null
    return b.runs.flatMap((r): unknown[] => (r.t === 'img' ? [[pictures.get(r.target) ?? r.target, on(r.cm)]] : r.t === 'ref' ? [r.text] : []))
  }
  return d.st.blocks.map((b) => JSON.stringify([plain(settled(b), on), more(settled(b)), b.t === 'tbl' && breaks(b)]))
}

/** what the XML has beside what is shown, and its letters (without spaces and comments), each as often as its row and cell are there */
function held(xml: string): { things: Map<string, number>; letters: string } {
  const things = new Map<string, number>()
  const add = (k: string, n: number) => things.set(k, (things.get(k) ?? 0) + n)
  const open = [{ name: '', times: 1, all: 1, letters: '' }]
  const close = () => {
    const e = open.pop()!
    if (!/^(?:office:annotation|svg:title|svg:desc)$/.test(e.name)) open[open.length - 1].letters += e.letters.repeat(e.times)
  }
  let at = 0
  const body = xml.replace(/^.*?<office:text[^>]*>|<\/office:text>.*$/gs, '').replaceAll('&#160;', '')
  for (const m of body.matchAll(/<(\/?)([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*"[^"]*")*)\s*(\/?)>/g)) {
    const [tag, end, name, attrs, self] = m
    open[open.length - 1].letters += body.slice(at, m.index).replace(/\s/g, '')
    at = m.index + tag.length
    if (end) {
      close()
      continue
    }
    const times = Number(/^table:(?:table-row|table-cell|covered-table-cell)$/.test(name) ? (/ table:number-(?:rows|columns)-repeated="(\d+)"/.exec(attrs)?.[1] ?? 1) : 1)
    const all = open[open.length - 1].all * times
    open.push({ name, times, all, letters: '' })
    // (what is named is there once, however often its row is shown)
    if (/^text:(?:bookmark|reference-mark|toc-mark)/.test(name)) add(name, 1)
    if (/^(?:text:(?:section|meta|note|page-number|page-count|date|change|sequence|ruby)|office:annotation|draw:|svg:title|table:(?:table|table-row|table-cell|covered-table-cell|table-header-rows)$)/.test(name)) add(name, all)
    const f = / table:formula="([^"]*)"/.exec(attrs)?.[1]
    if (f) add(`formula ${f}`, all)
    if (self) close()
  }
  return { things, letters: open[0].letters }
}
/** whether the letters of `a` are in `b`, in their order */
function within(a: string, b: string) {
  let i = 0
  for (const c of b) if (c === a[i]) i++
  return i >= a.length
}

const NAMES: [string, RegExp][] = [
  ['note', /<text:note [^>]*text:id="([^"]*)"/g],
  ['table', /<table:table [^>]*table:name="([^"]*)"/g],
  ['section', /<text:section [^>]*text:name="([^"]*)"/g],
  ['comment', /<office:annotation [^>]*office:name="([^"]*)"/g],
  ['comment’s end', /<office:annotation-end [^>]*office:name="([^"]*)"/g],
  ['bookmark', /<text:bookmark(?:-start)? [^>]*text:name="([^"]*)"/g],
  ['reference mark', /<text:reference-mark(?:-start)? [^>]*text:name="([^"]*)"/g],
  ['index mark', /<text:toc-mark-start [^>]*text:id="([^"]*)"/g],
]
const twice = (xml: string, re: RegExp) => {
  const all = [...xml.matchAll(re)].map((m) => m[1])
  return all.filter((x, i) => all.indexOf(x) !== i)
}

/** whether a row has more cells than its table has columns: LibreOffice shows none past the last one */
function wide(nodes: RChild[]): boolean {
  const attr = (n: RNode, a: string) => Number(getAttr(n, `table:number-columns-${a}`) ?? 1)
  const all = (n: RNode, q: string): RNode[] => n.c.flatMap((k) => (!isNode(k) || k.q === 'table:table' ? [] : k.q === q ? [k] : all(k, q)))
  return nodes.some((n) => {
    if (!isNode(n)) return false
    const columns = n.q === 'table:table' ? all(n, 'table:table-column').reduce((a, c) => a + attr(c, 'repeated'), 0) : 0
    return (columns > 0 && all(n, 'table:table-row').some((r) => all(r, 'table:table-cell').reduce((a, c) => a + attr(c, 'spanned') * attr(c, 'repeated'), 0) > columns)) || wide(n.c)
  })
}

/** where two texts part */
function parted(a: string, b: string) {
  let i = 0
  while (i < a.length && a[i] === b[i]) i++
  i = Math.max(0, i - 60)
  return `${a.slice(i, i + 260)}\n  ≠ ${b.slice(i, i + 260)}`
}

export interface Outcome {
  /** the edits made */
  log: string[]
  /** what is wrong with the saved file */
  wrong: string[]
  warnings: string[]
  /** why the document could not be saved */
  refused?: string
  xml?: string
  /** content.xml as it was */
  before?: string
}

/** makes the edits of a seed, in a document made of it or in `given`, and looks at what is saved */
export async function run(seed: number, given?: Blob): Promise<Outcome> {
  const rnd = random(seed)
  const file = given ?? (await document(rnd))
  const before = await (await zipOf(file)).text('content.xml')
  const d = await open(file)
  const log: string[] = []
  const did = new Set<string>()
  const state = { ids: 0 }
  for (let e = 0, n = 1 + rnd(6); e < n; e++) {
    const { name, run: edit, at } = edits(d, rnd, state)
    log.push(at)
    did.add(name)
    await edit()
    await d.settle()
  }
  const wrong: string[] = []
  const outcome: Outcome = { log, wrong, warnings: d.warnings, before }
  try {
    const out = await d.save()
    outcome.xml = out.content
    for (const [name, xml] of [['content.xml', out.content], ['styles.xml', out.styles || '<x/>'], ['manifest.xml', out.manifest || '<x/>']])
      try {
        sound(xml)
      } catch (e) {
        wrong.push(`${name}: ${(e as Error).message}`)
      }
    // ---- shown
    const word = await open(await d.client.call('save', 'docx'), {}, 'a.docx')
    const again = await open(out.blob)
    // (a reply is saved as a comment of its own, on the same words)
    const replies = new Set((await saying(word)).flatMap(([, text, reply]) => (reply ? [text] : [])))
    // (a heading has the number of its level in the file, one the file has no numbers for has none)
    const numbers = ['h1', 'h3', 'normal', 'updateStyle'].some((x) => did.has(x)) ? /(?<=\]),"[\d.]+ ",/ : /$^/
    const joined = d.warnings.some((w) => w.startsWith('A section that was joined'))
    const [a, b] = [await shown(word, replies), await shown(again, replies)].map((x) => x.map((l) => l.replace(numbers, ',null,')).filter((l) => !joined || l !== '["sect",null,false]'))
    // (a word its style shows capitalized is another one when it is cut or typed in: it is shown so once the file is opened)
    const same = [...did].every((x) => GENTLE.has(x) && x !== 'insert') ? (x?: string) => x : (x?: string) => x?.toLowerCase()
    const i = a.findIndex((x, k) => same(x) !== same(b[k]))
    const unsaid = d.warnings.some((w) => w.startsWith('The changed look of the style'))
    if (!unsaid && (i >= 0 || a.length !== b.length)) wrong.push(`block ${i} of ${a.length}, ${b.length}: ${parted(a[i] ?? '', b[i < 0 ? a.length : i] ?? '')}`)
    const said = async (q: Doc) => (await saying(q)).map(([, text]) => text).sort().join(' | ')
    const [ca, cb] = [await said(word), await said(again)]
    if (ca !== cb) wrong.push(`comments: ${ca}\n  ≠ ${cb}`)
    // (and the check of the product says the same)
    if (!wrong.length && d.warnings.some((w) => w.includes('may not show')) && !d.warnings.some((w) => w.startsWith('The number of a heading'))) wrong.push(`false alarm: ${d.warnings.at(-1)}`)
    // ---- not shown
    const [{ things: was, letters: had }, { things: now, letters: has }] = [held(before), held(out.content)]
    const gentle = [...did].every((x) => GENTLE.has(x)) && !d.warnings.some((w) => w.startsWith('A field'))
    // (cells beside those a table has columns for become cells once something is in them)
    const uneven = /(?:<table:covered-table-cell[^>]*\/>){3}/.test(before)
    for (const k of new Set([...was.keys(), ...now.keys()])) {
      if (uneven && /table-cell$/.test(k)) continue
      const [x, y] = [was.get(k) ?? 0, now.get(k) ?? 0]
      if (k.startsWith('formula') ? y > x && !did.has('paste') : gentle && x !== y && !(k === 'draw:g' && y > x) && !(did.has('reply') && k.startsWith('office:annotation'))) wrong.push(`${k}: ${x} before, ${y} after`)
    }
    // (a formula goes with its text, and that is told)
    if (![...did].some((x) => /^(del|merge|undo|cut)/.test(x)) && !d.warnings.some((w) => w.includes('with a formula')) && [...was].some(([k, x]) => k.startsWith('formula') && (now.get(k) ?? 0) < x)) wrong.push('a formula gone, not told')
    // (the letters are those of the file, whatever its styles make of them)
    if (gentle && !within(had, has)) wrong.push(`letters gone: ${parted(had, has)}`)
    if ([...did].every((x) => x !== 'insert' && (x === 'delete' || GENTLE.has(x))) && !within(has, had)) wrong.push(`other letters: ${parted(had, has)}`)
    for (const [name, re] of NAMES) if (twice(out.content, re).length && !twice(before, re).length) wrong.push(`${name} twice: ${twice(out.content, re)}`)
    for (const t of ['toc-mark', 'bookmark', 'reference-mark', 'change']) if (out.content.split(`<text:${t}-start`).length !== out.content.split(`<text:${t}-end`).length) wrong.push(`half a ${t}`)
    if (wide(parseRaw(out.content)) && !wide(parseRaw(before))) wrong.push('a row with more cells than columns')
    // ---- undone
    if (![...did].some((x) => NO_UNDO.has(x))) {
      await d.undoAll()
      const told = d.warnings.length
      if (Bun.hash(await bytesOf((await d.save()).blob)) !== Bun.hash(await bytesOf(file))) wrong.push('undone: other bytes than the file')
      if (d.warnings.length > told) wrong.push(`false alarm, undone: ${d.warnings.at(-1)}`)
    }
  } catch (e) {
    outcome.refused = (e as Error).message
  }
  for (const c of clients.splice(0)) c.destroy()
  return outcome
}

if (import.meta.main) {
  const [count, from, xml] = [Number(process.argv[2] ?? 500), Number(process.argv[3] ?? 1), process.argv[4]]
  const sum: Record<string, number> = {}
  const add = (k: string) => (sum[k] = (sum[k] ?? 0) + 1)
  // (of each kind, those in the smallest documents)
  const worst: Record<string, { size: number; text: string }[]> = {}
  const body = (x = '') => x.replace(/^.*?<office:text[^>]*>|<\/office:text>.*$/gs, '')
  for (let seed = from; seed < from + count; seed++) {
    let r: Outcome
    try {
      r = await run(seed)
    } catch (e) {
      r = { log: ['?'], wrong: [`threw: ${(e as Error).stack?.slice(0, 400)}`], warnings: [] }
      for (const c of clients.splice(0)) c.destroy()
    }
    if (xml) console.log(`${body(r.before)}\n\n${body(r.xml)}\n\n`, r.warnings, r.refused)
    if (r.refused) add(`refused: ${r.refused.slice(0, 90)}`)
    for (const w of new Set(r.warnings)) add(`told: ${w.slice(0, 90)}`)
    if (r.wrong.length) add('files with something wrong')
    for (const w of r.wrong) {
      const kind = `WRONG ${w.replace(/(:| \d).*/s, '')}`
      add(kind)
      const list = (worst[kind] ??= [])
      list.push({ size: r.before?.length ?? 0, text: `seed ${seed}: ${r.log.join(' ')}\n  ${w}\n  told: ${r.warnings}\n` })
      list.sort((x, y) => x.size - y.size).splice(3)
    }
  }
  for (const list of Object.values(worst)) for (const { size, text } of list) console.log(size, text)
  console.log(count, sum)
}
