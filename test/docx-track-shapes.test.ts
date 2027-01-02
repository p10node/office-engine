/**
 * The rule of Track changes over paragraph marks, by random edits of documents with headings, page breaks, section breaks,
 * tables, content controls, notes and other people's changes: Reject all gives the original, text and look and order;
 * Accept all what the same edits give with Track changes off; also in the file read again.
 */
import { afterEach, expect, test } from 'bun:test'
import { markOnly } from '../src/core/docx/sections'
import type { Paragraph } from '../src/core/docx/types'
import { isNode, local, parseRaw } from '../src/core/raw'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { findAll } from '../src/core/find'
import { type RRun, runsText } from '../src/react/edit/rich'
import { bareDocx } from './docx-builder'
import { problems } from './docx-valid'
import { closeAll, type Doc, open as openDoc, zipOf } from './odt-check'

afterEach(closeAll)

const xmlOf = async (d: Doc) => (await zipOf(await d.client.call('save'))).text('word/document.xml')
/** one line per paragraph, table and content control, its look and text, read from the XML itself */
function sig(xml: string): string[] {
  const out: string[] = []
  const attr = (n: any, a: string) => new RegExp(`\\s(?:\\w+:)?${a}="([^"]*)"`).exec(n.a)?.[1]
  const kids = (n: any): any[] => (n.c ?? []).filter(isNode)
  const kid = (n: any, l: string) => n && kids(n).find((c) => local(c.q) === l)
  const raw = (n: any): string => (typeof n.c === 'string' ? n.c : (n.c ?? []).map((c: any) => (typeof c === 'string' ? c : isNode(c) ? raw(c) : (c.text ?? c.s ?? ''))).join(''))
  const content = (n: any): string =>
    kids(n).map((c) => {
      const l = local(c.q)
      if (l === 'pPr' || l === 'rPr') return ''
      if (l === 't' || l === 'delText') return raw(c)
      if (l === 'instrText') return `{${raw(c)}}`
      if (l === 'br') return `[br ${attr(c, 'type') ?? ''}]`
      if (l === 'r') { const b = kid(kid(c, 'rPr'), 'b'); const s = content(c); return b && s ? `*${s}*` : s }
      if (['footnoteReference', 'commentRangeStart', 'commentRangeEnd', 'bookmarkStart', 'fldSimple', 'drawing', 'tab'].includes(l)) return `[${l}]` + content(c)
      return content(c)
    }).join('')
  const walk = (n: any) => {
    for (const c of kids(n)) {
      const l = local(c.q)
      if (l === 'p') {
        const pr = kid(c, 'pPr')
        const look = [attr(kid(pr, 'pStyle') ?? { a: '' }, 'val') ?? '', attr(kid(pr, 'jc') ?? { a: '' }, 'val') ?? '', kid(pr, 'numPr') ? 'num' : '', kid(pr, 'pageBreakBefore') && !/val="(0|false)"/.test(kid(pr, 'pageBreakBefore').a) ? 'PBB' : '', kid(pr, 'sectPr') ? 'SECT' : '', kid(pr, 'keepNext') ? 'KN' : ''].join('/')
        out.push(`${look}|${content(c).replace(/\*\*/g, '')}`)
      } else if (l === 'tbl') { out.push('<tbl>'); walk(c); out.push('</tbl>') }
      else if (l === 'tc') { const pr = kid(c, 'tcPr'), v = kid(pr, 'vMerge'); out.push(`<tc${attr(kid(pr, 'gridSpan') ?? { a: '' }, 'val') ?? ''}${v ? (attr(v, 'val') ?? 'continue') : ''}>`); walk(c) }
      else if (l === 'sectPr') continue
      else { if (l === 'sdt') out.push('<sdt>'); walk(c) }
    }
  }
  const root: any = parseRaw(xml)
  walk({ c: Array.isArray(root) ? root : [root] })
  return out
}

const t = (x: string, rpr = '') => `<w:r>${rpr}<w:t xml:space="preserve">${x}</w:t></w:r>`
const p = (c: string, ppr = '') => `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${c}</w:p>`
const BY = 'w:author="Alice" w:date="2026-10-01T09:00:00Z"'
const styles = '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/></w:style>'
const cell = (...ps: string[]) => `<w:tc><w:tcPr/>${ps.join('')}</w:tc>`
const SHAPES: Record<string, string> = {
  head: p(t('Title'), '<w:pStyle w:val="Heading1"/>') + p(t('Body text one')) + p('', '<w:pStyle w:val="Quote"/>') + p(t('Second ') + t('bold', '<w:rPr><w:b/></w:rPr>') + t(' tail'), '<w:jc w:val="center"/>'),
  pbb: p(t('Alpha beta')) + p(t('Gamma delta'), '<w:pageBreakBefore/>') + p(t('Epsilon')),
  brk: p(t('before') + '<w:r><w:br w:type="page"/></w:r>' + t('after'), '<w:jc w:val="right"/>') + p(t('Next one')) + p('<w:r><w:br w:type="page"/></w:r>' + t('start')),
  sect: p(t('Part one')) + p(t('end of section'), '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>') + p(t('Part two')) + p(t('More')),
  tbl: p(t('Above table')) + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(p(t('cell one')), p(t('cell two'), '<w:jc w:val="center"/>'))}${cell(p(t('other')))}</w:tr></w:tbl>` + p(t('Below table')) + p(t('Last')),
  rows: p(t('Fees below')) + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="1000"/></w:tblGrid><w:tr>${cell(p(t('Item')))}${cell(p(t('Price')))}${cell(p(t('No')))}</w:tr><w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${p(t('North'))}</w:tc>${cell(p(t('ten')), p(t('or so')))}${cell(p(t('a')))}</w:tr><w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>${p('')}</w:tc>${cell(p(t('twelve')))}${cell(p(t('b')))}</w:tr></w:tbl>` + p(t('Deposit of thirty')) + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(p(t('wide')))}${cell(p(t('cell')))}</w:tr><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${p(t('over both'))}</w:tc></w:tr></w:tbl>` + p(t('Between them'), '<w:jc w:val="center"/>') + p(t('Signed')),
  rich: p(t('See note') + '<w:r><w:footnoteReference w:id="1"/></w:r>' + t(' and ') + t(' here')) + p('<w:bookmarkStart w:id="0" w:name="bm"/>' + t('Marked words') + '<w:bookmarkEnd w:id="0"/>') + p('<w:sdt><w:sdtContent>' + t('controlled') + '</w:sdtContent></w:sdt>' + t(' free')),
  sdtb: p(t('Outside')) + `<w:sdt><w:sdtPr/><w:sdtContent>${p(t('Inside one'))}${p(t('Inside two'))}</w:sdtContent></w:sdt>` + p(t('After')),
  other: p(t('Keep ') + `<w:del w:id="1" ${BY}><w:r><w:delText>old </w:delText></w:r></w:del><w:ins w:id="2" ${BY}>${t('new ')}</w:ins>` + t('text')) + p(t('Split here'), `<w:rPr><w:ins w:id="3" ${BY}/></w:rPr>`) + p(t('joined'), `<w:rPr><w:del w:id="4" ${BY}/></w:rPr>`) + p(t('Final')),
}

let seed = 1
const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
/** paragraphs as they read accepted: [container, [pa...]] */
function lines(d: Doc) {
  const out: { c: string; parts: { pa: string; p: Paragraph }[] }[] = []
  const list = (blocks: any[], pre: string) => {
    let cur: (typeof out)[number] | null = null
    blocks.forEach((b, i) => {
      const pa = pre + i
      if (b.t === 'p' && d.ed.para(pa)) {
        if (!cur) out.push((cur = { c: pre, parts: [] }))
        cur.parts.push({ pa, p: b })
        const then = blocks[i + 1]
        // (a page break put in: it and the paragraph mark after it stand at the end of the line)
        if (then?.t === 'p' && markOnly(then) && then.pid === b.pid) return
        if (b.end?.k !== 'del' && !(then?.br?.tc?.k === 'del' && then.pid === b.pid)) cur = null
      } else if (b.t === 'sect' && cur) {
        // (the mark before it is struck: the break goes with it, and the line goes on)
      } else if (b.t !== 'tbl' || b.rows.some((r: any) => r.tc?.k !== 'del')) {
        cur = null
        // (a merged cell of a deleted row is of the next one that is not)
        const gone = (r: any, ri: number, c: any) => c.tc?.k === 'del' || (r.tc?.k === 'del' && b.rows.slice(ri, ri + c.rowSpan).every((x: any) => x.tc?.k === 'del'))
        if (b.t === 'tbl') b.rows.forEach((r: any, ri: number) => r.cells.forEach((c: any, ci: number) => gone(r, ri, c) || list(c.blocks, `${pa}.${ri}.${ci}.`)))
      }
    })
  }
  list(d.st.blocks, '')
  return out
}
const liveLen = (l: ReturnType<typeof lines>[number]) => l.parts.reduce((n, x) => n + x.p.runs.reduce((m, r: any) => m + (r.tc?.k === 'del' ? 0 : r.t === 'text' ? r.text.length : 1), 0), 0)
function place(d: Doc, [li, o]: number[], after: boolean) {
  const l = lines(d)[li]
  let at = 0
  for (const { pa, p } of l.parts) {
    let k = 0
    for (const r of p.runs as any[]) {
      if (!after && o === at) return { pa, o: k }
      const len = r.t === 'text' ? r.text.length : 1
      if (r.tc?.k !== 'del') {
        if (after ? o < at + len : o <= at + len) return { pa, o: k + o - at }
        at += len
      }
      k += len
    }
    if (!after && o === at) return { pa, o: k }
    const then = l.parts[l.parts.findIndex((x) => x.pa === pa) + 1]
    if (!then || (p.end?.k !== 'del' && then.p.br?.tc?.k !== 'del')) return { pa, o: k }
  }
  throw new Error('no place')
}
/** the matches of `q` that take in no deleted text (that Find and Replace pass over it is not what is tested here) */
const live = (p: Paragraph, q: string) => {
  let o = 0
  const struck = p.runs.flatMap((r) => {
    const from = o
    o += r.t === 'text' ? r.text.length : 1
    return r.tc?.k === 'del' ? [[from, o]] : []
  })
  return findAll(runsText(p.runs as RRun[]), q, 50).filter(([a, b]) => !struck.some(([x, y]) => a < y && b > x))
}
const WORDS = ['xy', 'Q', ' z ', 'one\ntwo', '\n', 'a\nb\nc']
const HTML = ['<p>p1</p><h1>H one</h1>', '<h1>Big</h1><p>small</p>', '<p>x</p><p></p><p>y</p>', '<p style="text-align:center">mid</p><p>end</p>']
// (formatting is not tracked: only that of a line just inserted, which goes with the line; no pasted lists, which are
// formatting of their paragraphs)
const KINDS = ['cells', 'newfmt', 'type', 'enter', 'back', 'del', 'seldel', 'repl', 'paste', 'pbreak'] as const
const TABLE = ['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'delTable'] as const
async function step(d: Doc, k: string, s: number[], e: number[], extra: number) {
  const caret = s[0] === e[0] && s[1] === e[1]
  const from = place(d, s, caret ? k === 'del' : true)
  const sel = { a: from, f: caret ? from : place(d, e, false) }
  d.ed.input.lastSel = sel
  d.ed.input.sel = () => d.ed.input.lastSel
  if ((TABLE as readonly string[]).includes(k)) return d.ed.tableOp(k as (typeof TABLE)[number])
  if (k === 'type') opInsert(d.ed, sel, WORDS[extra % WORDS.length])
  else if (k === 'enter') opEnter(d.ed, sel)
  else if (k === 'back') opBackspace(d.ed, sel)
  else if (k === 'del') opDeleteForward(d.ed, sel)
  else if (k === 'seldel') opDelete(d.ed, sel)
  else if (k === 'repl') {
    const q = ['e', 'a', 't', 'one'][extra % 4]
    const found = lines(d).flatMap((l) => l.parts.flatMap((x) => live(x.p, q).map(([a, b]) => ({ pa: x.pa, a, b }))))
    for (const m of found.reverse()) opInsert(d.ed, { a: { pa: m.pa, o: m.a }, f: { pa: m.pa, o: m.b } }, q.toUpperCase() + q)
  } else if (k === 'paste') {
    ;(d.ed as any).pasteRich(sel, { files: [], getData: (ty: string) => (ty === 'text/html' ? HTML[extra % HTML.length] : '') })
    await Bun.sleep(15)
  }
  else if (k === 'pbreak') d.ed.insertPageBreak()
  else if (k === 'cells') {
    const html = `<table><tr><td>${extra % 2 ? 'cell one' : 'n1'}</td><td>${extra % 3 ? '<p>n2</p><p>n3</p>' : ''}</td></tr></table>`
    ;(d.ed as any).pasteRich({ a: from, f: from }, { files: [], getData: (ty: string) => (ty === 'text/html' ? html : '') })
    await Bun.sleep(15)
  }
  else if (k === 'newfmt') {
    // Enter at the start or the end of a line, the new line formatted, maybe typed in
    opEnter(d.ed, sel)
    await d.settle()
    const pa = s[1] === 0 ? from.pa : from.pa.replace(/\d+$/, (n) => String(+n + 1))
    const at = { a: { pa, o: 0 }, f: { pa, o: 0 } }
    d.ed.input.lastSel = at
    if (extra % 4 === 1) d.ed.toggleList('bullet')
    else if (extra % 4 === 2) d.ed.setPara({ align: 'justify' }, { align: 'justify' }, at)
    else d.ed.setPara({ style: extra % 4 ? 'Quote' : 'Heading1' }, {}, at)
    await d.settle()
    if (extra % 3) opInsert(d.ed, at, 'New')
  }
  await d.settle()
  return true
}
const open = async (body: string) => openDoc(await bareDocx(body, { styles }), {}, 'test.docx')
const decide = async (file: Blob, accept: boolean) => {
  const d = await openDoc(file, {}, 'again.docx')
  d.ed.review(accept, true)
  await d.settle()
  return { left: d.ed.changeCount(), xml: await xmlOf(d) }
}
/**
 * The text of each line; an emptied content control may stand at another place among the lines, so it is left out. (A row
 * put in under a merged cell whose last row is deleted is one of that cell's until the deletion is accepted.)
 */
const textOnly = (s: string[]) => s.filter((l) => l !== '<sdt>').map((l) => (l.startsWith('<') ? l.replace(/restart|continue/, '') : l.slice(l.indexOf('|') + 1).replace(/\*/g, '')))
/**
 * The same, with the look of a line saying that a page starts at it where the break is in the text at the end of the one
 * before: a page break is put in so with Track changes on, as the property of a paragraph is no tracked change. (Put in
 * right after another one it is a second; without Track changes the property adds nothing to the break before it.)
 */
const pages = (s: string[]) => {
  let next = false
  return s.map((l) => {
    if (l.startsWith('<')) return l
    const [look, ...rest] = l.split('|')
    const text = rest.join('|')
    const parts = look.split('/')
    if (next) parts[3] = 'PBB'
    next = text.endsWith('[br page]')
    return `${parts.join('/')}|${text.replace(/(\[br page\])+$/, '')}`
  })
}
/** an object, a note's reference or a field, goes for real when it is deleted: a selection over one is left out */
const hasObject = (d: Doc) => d.st.blocks.some((b) => b.t === 'p' && b.runs.some((r) => r.t !== 'text'))

const RUNS = Number(process.env.FUZZ_SEEDS ?? 1)

async function random(shape: string, runs: number, steps: number) {
  const base = await open(SHAPES[shape])
  const original = sig((await decide(await base.client.call('save'), false)).xml)
  for (let run = 0; run < runs; run++) {
    seed = run * 7919 + 17
    const on = await open(SHAPES[shape])
    const off = await open(SHAPES[shape])
    if (shape === 'other') {
      off.ed.review(true, true)
      await off.settle()
    }
    on.ed.setTracking(true)
    const log = [shape, `run ${run}`]
    let lineGone = false
    for (let i = 0; i < 1 + rnd(steps); i++) {
      const L = lines(off)
      const a = [rnd(L.length), 0]
      a[1] = rnd(liveLen(L[a[0]]) + 1)
      if (rnd(3) === 0) a[1] = rnd(2) ? 0 : liveLen(L[a[0]])
      let b = a
      if (rnd(3) === 0) {
        const near = L.map((x, i) => [x, i] as const).filter(([x]) => x.c === L[a[0]].c)
        const j = near[rnd(near.length)][1]
        b = [j, rnd(liveLen(L[j]) + 1)]
      }
      const [s, e] = [a, b].sort((x, y) => x[0] - y[0] || x[1] - y[1])
      const k = shape === 'rows' && rnd(2) ? TABLE[rnd(TABLE.length)] : KINDS[rnd(KINDS.length)]
      const extra = rnd(1000)
      if (k === 'cells' && !L[s[0]].c) continue
      if (k === 'newfmt') {
        if (!liveLen(L[s[0]])) continue
        s[1] = extra % 2 ? 0 : liveLen(L[s[0]])
        e.splice(0, 2, ...s)
        // (at the end of what is before a page break the new line is no paragraph of its own: the one after the break is)
        if (s[1] && L[s[0]].parts.some((x) => { const after = off.ed.para(x.pa.replace(/\d+$/, (n) => String(+n + 1))); return !!after?.br && after.pid === x.p.pid })) continue
      }
      if (hasObject(off) && (s[0] !== e[0] || s[1] !== e[1] || k === 'back' || k === 'del')) continue
      if ((TABLE as readonly string[]).includes(k)) {
        // (what cannot be tracked is not done)
        if (!L[s[0]].c || !(await step(on, k, s, s, extra))) continue
        await on.settle()
        log.push(`${k} ${s}`)
        await step(off, k, s, s, extra)
        await off.settle()
        continue
      }
      // (Delete before a page break put in takes the break, and by a second press the paragraph mark after it, as in Word)
      if (k === 'del' && s[1] === liveLen(L[s[0]]) && lines(on)[s[0]].parts.some((x) => markOnly(x.p))) continue
      // (a key at the edge of a line does nothing where a deleted table is beside it)
      if (shape === 'rows' && ((k === 'back' && !s[1]) || (k === 'del' && s[1] === liveLen(L[s[0]])))) continue
      // (over a table: from a paragraph beside it to another. Over a section break the two stay apart, as the first holds it)
      const across = s[0] !== e[0] && !off.ed.span(L[s[0]].parts[0].pa, L[e[0]].parts.at(-1)!.pa)
      if (across && (L[s[0]].c || L[e[0]].c || (k !== 'seldel' && k !== 'type'))) continue
      // a whole line or an empty one taken out: see below
      if ((s[0] !== e[0] && s[1] === 0) || !liveLen(L[s[0]]) || (k === 'back' && !s[1] && s[0] > 0 && !liveLen(L[s[0] - 1]))) lineGone = true
      // (nor is the look of a pasted heading or centered line given to the paragraph it goes into, as it is with tracking off)
      if (k === 'paste') lineGone = true
      log.push(`${k}(${extra}) ${s}..${e}`)
      await step(off, k, s, e, extra)
      await step(on, k, s, e, extra)
    }
    const where = log.join('; ')
    const file = await on.client.call('save')
    expect([where, problems(await xmlOf(on))]).toEqual([where, []])
    const expected = sig(await xmlOf(off))
    const rejected = await decide(file, false)
    const accepted = await decide(file, true)
    expect([where, rejected.left, accepted.left]).toEqual([where, 0, 0])
    expect([where, problems(rejected.xml), problems(accepted.xml)]).toEqual([where, [], []])
    expect([where, sig(rejected.xml)]).toEqual([where, original])
    expect([where, textOnly(pages(sig(accepted.xml)))]).toEqual([where, textOnly(pages(expected))])
    const starts = (s: string[]) => pages(s).filter((l) => l !== '<sdt>').flatMap((l, i) => (/^[^|<]*PBB/.test(l) ? [i] : []))
    expect([where, starts(sig(accepted.xml))]).toEqual([where, starts(expected)])
    // The look, of single edits: Accept all of a whole deleted line leaves the next one as that is (Word), where the edit
    // with tracking off gives it the deleted one's look; and after several edits what is typed behind a deleted mark has
    // the look of the paragraph that mark belongs to, as formatting is not tracked
    if (log.length === 3 && !lineGone) expect([where, pages(sig(accepted.xml)).filter((l) => l !== '<sdt>')]).toEqual([where, pages(expected).filter((l) => l !== '<sdt>')])
    closeAll()
  }
}

for (const shape of Object.keys(SHAPES)) {
  test(`random edits, ${shape}: single ones`, () => random(shape, RUNS * 40, 1), 60_000)
  test(`random edits, ${shape}: several`, () => random(shape, RUNS * 30, 5), 60_000)
}
