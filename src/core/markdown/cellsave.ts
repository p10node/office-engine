/**
 * The save of a table of HTML with Markdown in its cells (see htmlcells.ts). The paragraphs of each stretch of Markdown
 * are taken out of the table and one paragraph, the stretch's number, is put in their place: what is left is a block of
 * HTML, saved as any other (`mergeSource`), and a number goes where its paragraphs went, with a row that was moved or
 * into a cell that others were merged with. Each stretch is saved as the Markdown file it is by itself, and written in
 * the place of its number again, with a blank line on each side: without them it would be text of the HTML.
 */
import { paragraphOrder, type ImportPara } from '../convert'
import type { Block, Paragraph, Table } from '../docx/types'
import { cssFont } from '../fonts'
import { key, nothing, type Run, type SourceUnit, type Unit, type Whole } from './held'
import { MARKED, marked, type Filled, type Part, type Stretch } from './htmlcells'
import { saysNothing } from './rules'
import type { Lost } from './save'

/** a stretch as it is saved */
export interface PartSaved {
  text: string
  lost: Lost[]
  /** the paragraphs in it that are of blocks of HTML */
  html?: Set<number>
  /** the footnotes with a mark in it, and those with one in its code */
  cites: number[]
  noted: number[]
}

/**
 * Saves the stretch `s` (undefined: a new one, in a cell that aligns it as `al`) after it was edited into `blocks`;
 * `opened`: what it opened as.
 */
export type SavePart = (s: Stretch | undefined, blocks: Block[], opened: Block[] | undefined, al: Whole['al']) => PartSaved

export interface TakenOut {
  /** the blocks of the document with a number in the place of each stretch */
  blocks: Block[]
  /** the number of a paragraph of `blocks` in a document of the HTML alone */
  number: (pid: number) => number
  /** the text saved of the HTML with the stretches in it, and what these say (see `innerKey`); `close`: see `put` */
  putBack: (html: string, close: boolean) => { text: string; inner: string }
  /** the blocks a reader has of `blocks` then: as `unnumbered`, and nothing for a stretch with nothing left */
  said: (blocks: Block[]) => Block[]
  lost: Lost[]
  cites: number[]
  noted: number[]
  /** the stretches with something in them that the cell aligns */
  aligned: Set<number>
  /** the paragraphs of the document that are of the HTML, or of blocks of HTML in the stretches */
  html: Set<number>
}

type HtmlUnit = SourceUnit & { k: 'html' }

/** the stretch each paragraph of the block is of, by its number in the document */
function stretchesByPid(o: HtmlUnit, { stretches }: Filled): Map<number, Stretch> {
  const out = new Map<number, Stretch>()
  for (const s of stretches) for (let k = 0; k < s.count; k++) out.set(o.pid + s.at + k, s)
  return out
}

/** the paragraphs of the block `o` that are of its HTML */
export function htmlPids(o: HtmlUnit): number[] {
  const { filled, count } = o.html!
  return filled ? [...filled.own.keys()].map((k) => o.pid + k) : Array.from({ length: count }, (_, k) => o.pid + k)
}

/** the footnotes with a mark in the Markdown of these blocks */
export function citedIn(units: SourceUnit[], out: Set<number> = new Set()): Set<number> {
  for (const u of units) {
    if (u.k === 'html') for (const s of u.html?.filled?.stretches ?? []) citedIn(s.read.units, out)
    for (const r of u.k === 'text' ? u.runs : u.k === 'table' ? u.rows.flat(2) : []) if (r.note) out.add(r.note)
  }
  return out
}

/** a unit with its pictures told apart by what they show: each reading numbers them anew */
function bySource(u: SourceUnit): Unit {
  if (!u.pictures?.length) return u
  const src = new Map(u.pictures.map((p) => [p.pic, p.src]))
  const run = (r: Run): Run => (r.pic === undefined ? r : { ...r, pic: 0, alt: `${src.get(r.pic)} ${r.alt ?? ''}` })
  return u.k === 'text' ? { ...u, runs: u.runs.map(run) } : u.k === 'table' ? { ...u, rows: u.rows.map((r) => r.map((c) => c.map(run))) } : u
}

const unitsKey = (units: SourceUnit[]): string => units.flatMap((u) => (nothing(u) ? [] : [key(bySource(u)) + innerKey(u)])).join('\n')
/** what the Markdown in a block says, to be compared with another reading of its text */
export const innerKey = (u: SourceUnit): string => joined((u.html?.filled?.stretches ?? []).map((s) => unitsKey(s.read.units)))
/** (two stretches with nothing between them are one to a reader) */
const joined = (keys: string[]) => keys.filter(Boolean).join('\n')

/** a paragraph of the HTML as the document it opens as has it */
function asOpened(p: ImportPara, pid: number, text: string): Paragraph {
  const { font, ...set } = p.runs[0]?.set ?? {}
  return {
    t: 'p', pid,
    ps: { ...(p.align ? { align: p.align } : {}), ...(p.bidi ? { bidi: true } : {}), ...(p.indent ? { indL: p.indent * 36 } : {}), ...(p.heading ? { outline: p.heading - 1 } : {}) },
    ...(p.list ? { lst: p.list, ilvl: p.level ?? 0, ...(p.list === 'number' ? { marker: { num: { n: p.start ?? 1, fmt: p.fmt ?? 'decimal' } } } : {}) } : {}),
    runs: [{ t: 'text', text, s: { ...set, ...(font ? { font: cssFont(font) } : {}) }, ...(p.runs[0]?.href ? { href: p.runs[0].href } : {}) }],
  } as unknown as Paragraph
}

/** nothing stands in the paragraph, and it draws nothing */
const empty = (b: Block) => b.t === 'p' && saysNothing(b) && !b.ps.bBottom && b.code === undefined && !b.lst

/** the paragraphs in the cells of the table, but for those of a table in one */
const inCells = (t: Table): Paragraph[] => t.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.filter((b): b is Paragraph => b.t === 'p')))

/** takes the stretches out of `blocks`, the document's of the block `o`; `opened`: those it opened as */
export function takeOut(o: HtmlUnit, blocks: Block[], opened: Block[] | undefined, save: SavePart, read: (text: string) => SourceUnit[]): TakenOut {
  const filled = o.html!.filled!
  const byPid = stretchesByPid(o, filled)
  const isOwn = (pid: number | undefined) => pid !== undefined && filled.own.has(pid - o.pid)
  const texts: string[] = filled.parts.map((p) => p.text)
  /** what each stretch that is not as it was says */
  const says = new Map<number, string>()
  const out: TakenOut = { blocks: [], number: () => 0, putBack: () => ({ text: '', inner: '' }), said: (b) => b, lost: [], cites: [], noted: [], aligned: new Set(), html: new Set() }

  /** the stretch a block is of; null: a new one, which says nothing of it */
  const stretchOf = (b: Block): Stretch | undefined | null => {
    if (b.t === 'tbl') {
      // (a table of the Markdown, and not one with the Markdown in it)
      let none = true
      for (const p of inCells(b)) {
        if (p.pid === undefined) continue
        const s = byPid.get(p.pid)
        if (s && s.inTable[p.pid - o.pid - s.at]) return s
        if (s || isOwn(p.pid)) none = false
      }
      return none ? null : undefined
    }
    if (b.t !== 'p') return undefined
    const s = byPid.get(b.pid!) ?? (isOwn(b.pid) ? undefined : byPid.get(b.from!))
    return s ?? (isOwn(b.pid) || isOwn(b.from) ? undefined : null)
  }

  interface Group {
    s: Stretch | undefined
    blocks: Block[]
  }
  /** blocks one after another, those of one stretch together: a new one is of what stands before it, else behind it */
  const groups = (list: Block[], inCell: boolean): Group[] => {
    const of = list.map(stretchOf)
    const made: Group[] = []
    list.forEach((b, i) => {
      let s = of[i]
      if (s === null) s = i ? of[i - 1] : inCell ? of.find((x) => x !== null) : undefined
      of[i] = s ?? undefined
      const last = made[made.length - 1]
      if (last && last.s === of[i]) last.blocks.push(b)
      else made.push({ s: of[i]!, blocks: [b] })
    })
    return made
  }

  /** the blocks of a stretch as those of the file it is by itself */
  const byItself = (s: Stretch | undefined, list: Block[], inCell: boolean, had: Map<number, number>): Block[] => {
    let made = s?.count ?? 0
    const numbers = new Map<number, number>()
    const number = (pid: number) => {
      let n = s && byPid.get(pid) === s ? pid - o.pid - s.at + 1 : numbers.get(pid)
      if (n === undefined) numbers.set(pid, (n = ++made))
      had.set(n, pid)
      return n
    }
    const [q, depth] = inCell ? [0, 0] : [o.q, o.depth]
    const one = (b: Block, q: number, depth: number): Block => {
      if (b.t === 'tbl') return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map((x) => one(x, 0, 0)) })) })) }
      if (b.t !== 'p') return b
      let ps = b.ps
      // (out of the quote or the item all of the block stands in)
      if ((q || depth) && !b.lst) {
        const bar = ps.bLeft && q ? { ...ps.bLeft, space: (ps.bLeft.space ?? 0) - q } : ps.bLeft
        const indL = (ps.indL ?? 0) - q * 18 - depth * 36
        ps = { ...ps, bLeft: bar && (bar.space ?? 0) > QUOTE ? bar : undefined, indL: indL > 0.5 ? indL : undefined } as typeof ps
      }
      return { ...b, ps, ...(b.pid !== undefined ? { pid: number(b.pid) } : {}), ...(b.from !== undefined ? { from: number(b.from) } : {}) }
    }
    return list.map((b) => one(b, q, depth))
  }

  // what each stretch opened as
  const openedAs = new Map<Stretch, Block[]>()
  const look = (list: Block[], inCell: boolean) => {
    for (const g of groups(list, inCell)) {
      if (g.s) openedAs.set(g.s, byItself(g.s, g.blocks, inCell, new Map()))
      else for (const b of g.blocks) if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) look(c.blocks, true)
    }
  }
  if (opened) look(opened, false)

  const used = new Set<Stretch>()
  const take = (list: Block[], inCell: boolean): Block[] =>
    groups(list, inCell).flatMap(({ s, blocks: g }): Block[] => {
      if (!s) return g.map((b) => (b.t !== 'tbl' ? b : { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: take(c.blocks, true) })) })) }))
      const first = !used.has(s) && g.some((b) => pidsIn(b).some((pid) => byPid.get(pid) === s))
      // (an empty line of a cell that is new, or was split off one: nothing to write, nor that it is a heading as the one
      // it was made from)
      if (!first && g.every(empty)) return g.map((b) => (b.t === 'p' && b.ps.outline !== undefined ? { ...b, ps: { ...b.ps, outline: undefined } } : b))
      const had = new Map<number, number>()
      const own = byItself(first ? s : undefined, g, inCell, had)
      const was = first ? openedAs.get(s) : undefined
      if (first) used.add(s)
      // (a new one is aligned as the cell it is in, when all of it is: whether that is so shows when the file is read again)
      const sides = new Set(first || !inCell ? [] : g.map((b) => (b.t === 'p' ? b.ps.align : undefined)))
      const [side] = sides.size === 1 ? sides : []
      const al = side === 'distribute' ? undefined : side
      const saved = save(first ? s : undefined, own, was, al === 'left' ? '' : (al ?? ''))
      out.lost.push(...saved.lost)
      out.cites.push(...saved.cites)
      out.noted.push(...saved.noted)
      for (const pid of saved.html ?? []) if (had.has(pid)) out.html.add(had.get(pid)!)
      const n = first ? s.n : texts.length
      texts[n] = first ? saved.text : saved.text.replace(/\n+$/, '')
      says.set(n, unitsKey(read(texts[n])))
      // (code stands at the left wherever it is)
      if (own.some((b) => b.t !== 'p' || b.code === undefined)) out.aligned.add(n)
      return [asOpened(first ? s.as : { runs: [], ...(al ? { align: al } : {}) }, -1 - n, marked(n))]
    })
  out.blocks = take(blocks, false)
  for (const b of out.blocks) for (const pid of pidsIn(b)) if (pid >= 0) out.html.add(pid)

  const order = paragraphOrder(filled.paras)
  const places = new Map(filled.stretches.map((s) => [-1 - s.n, order.indexOf(s.as) + 1]))
  let made = order.length
  out.number = (pid) => {
    const own = filled.own.get(pid - o.pid)
    if (own !== undefined) return own + 1
    return places.get(pid) ?? (places.set(pid, ++made), made)
  }
  const were = new Map(filled.stretches.map((s) => [s.n, s]))
  out.putBack = (html, close) => ({
    text: put(html, texts, filled.parts, filled.html, close),
    inner: joined([...html.matchAll(new RegExp(MARKED.source, 'g'))].map(([, n]) => says.get(+n) ?? unitsKey(were.get(+n)?.read.units ?? []))),
  })
  out.said = (blocks) =>
    blocks.map((b): Block => {
      if (b.t === 'tbl') return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: out.said(c.blocks) })) })) }
      if (b.t !== 'p') return b
      return { ...b, runs: b.runs.map((r) => {
        const n = r.t === 'text' ? MARKED.exec(r.text)?.[1] : undefined
        return r.t === 'text' && n !== undefined ? { ...r, text: texts[+n].trim() ? marked(0) : '' } : r
      }) }
    })
  return out
}

/** a quote's bar stands this far from the text, before the quotes are counted (see `QUOTE_SPACE`) */
const QUOTE = 6

function pidsIn(b: Block, out: number[] = []): number[] {
  if (b.t === 'p') {
    if (b.pid !== undefined) out.push(b.pid)
  } else if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) for (const x of c.blocks) pidsIn(x, out)
  return out
}

/** elements that only hold the number, as the writer of HTML puts them around a text */
const AROUND = /^<(p|span|strong|em|b|i|u|s|sup|sub|font|a|code|h[1-6])(?:\s[^<>]*)?>\s*$/i
const DEEP = /^(?: {4}| {0,3}\t)/
const isBlank = (line: string) => !/[^ \t]/.test(line)

/**
 * The text `html` with `texts` in the place of their numbers, each on lines of its own between blank ones. One that is
 * as the file has it (`parts`) stands as close to what is beside it as it did, but not on the line of a tag: where that
 * line is none of a paragraph any more, it would be text of HTML. `close`: any that stood right beside something does so
 * again, there too.
 */
function put(html: string, texts: string[], parts: Part[], source: string, close: boolean): string {
  /** the lines of the file that stand indented behind a blank one: text of a `<pre>`, a comment */
  const kept = new Set(source.split('\n').filter((l, k, all) => k > 0 && DEEP.test(l) && isBlank(all[k - 1])))
  let out = ''
  let at = 0
  /** (behind a blank line an indented line is code to Markdown, where the file had it behind another one) */
  const add = (piece: string) => {
    const begun = out.lastIndexOf('\n')
    let line = out.slice(begun + 1)
    let after = begun > 0 && isBlank(out.slice(out.lastIndexOf('\n', begun - 1) + 1, begun))
    out += piece.split('\n').map((l) => {
      const code = after && isBlank(line) && DEEP.test(l) && /^\s*</.test(l) && !kept.has(l)
      after = isBlank(line + l)
      line = ''
      return code ? l.trimStart() : l
    }).join('\n')
  }
  for (let m = nextMark(html, 0); m; m = nextMark(html, at)) {
    const n = Number(m[1])
    let [from, to] = [m.index, m.index + m[0].length]
    if (html.startsWith('<!--', from - 4)) [from, to] = [from - 4, to + 3]
    else {
      for (;;) {
        const lt = html.lastIndexOf('<', from - 1)
        const tag = lt >= at && AROUND.exec(html.slice(lt, from))
        const end = tag && new RegExp(`^\\s*</${tag[1]}\\s*>`, 'i').exec(html.slice(to, to + 200))
        if (!tag || !end) break
        ;[from, to] = [lt, to + end[0].length]
      }
    }
    add(html.slice(at, from))
    at = to
    const text = texts[n] ?? ''
    const part = parts[n] as Part | undefined
    const as = (was: string | undefined, online?: true) => was !== undefined && (close || (!online && part!.text === text))
    // the line it stands on is its own
    const line = out.slice(out.lastIndexOf('\n') + 1)
    if (!text) {
      if (isBlank(line) && html[at] === '\n') at++
      continue
    }
    if (isBlank(line)) out = out.slice(0, out.length - line.length)
    else out += '\n'
    const above = out.slice(out.lastIndexOf('\n', out.length - 2) + 1, -1)
    const stands = !!part && as(part.above, part.begins)
    if (stands && part!.begins) out = out.slice(0, -1)
    else if (out && !isBlank(above) && !stands) out += '\n'
    out += text
    const eol = html.indexOf('\n', at)
    const rest = html.slice(at, eol < 0 ? html.length : eol)
    if (!isBlank(rest)) {
      out += '\n\n'
      while (html[at] === ' ' || html[at] === '\t') at++
      continue
    }
    if (eol < 0) {
      at = html.length
      break
    }
    at = eol
    const next = html.indexOf('\n', eol + 1)
    const below = html.slice(eol + 1, next < 0 ? html.length : next)
    const stood = !!part && as(part.below, part.ends)
    if (stood && part!.ends) at++
    else if (!isBlank(below) && !stood) out += '\n'
  }
  add(html.slice(at))
  return out
}

function nextMark(html: string, from: number): RegExpExecArray | null {
  const mark = new RegExp(MARKED.source, 'g')
  mark.lastIndex = from
  return mark.exec(html)
}

/** the text with every number the same: how the stretches are counted is no matter of what a block says */
export const unnumbered = (text: string) => text.replace(new RegExp(MARKED.source, 'g'), marked(0))
