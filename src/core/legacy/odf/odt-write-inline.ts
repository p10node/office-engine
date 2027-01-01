/**
 * The content of a paragraph of the edited document → OpenDocument text. A paragraph is read as atoms (stretches of
 * text, objects, points between them), each knowing by its mark which elements of the source it was in: those are
 * opened again around it as the source has them, and what the text looks like beyond them goes into automatic text
 * styles. Objects, fields, notes, bookmarks and comments are written as the source has them.
 */
import { TARGET_BOOKMARK } from './odt-record'
import { escAttr, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, rootEl, serialize, setAttr, type RNode } from '../../raw'
import { decodeEntities } from '../../xml'
import { children, type ONode } from './common'
import type { Cased, OdtRecord } from './odt-record'
import type { OdtStyles, RunCtx } from './odt-styles'
import { attrsOf, markOf, type Props, propsKey, propsOf, type StyleWriter, textPatch } from './odt-write-styles'

export interface Link {
  /** the text:a it is (0: made in the editor, or pointed elsewhere) */
  id: number
  rid?: string
  anchor?: string
}

export type Atom = { link?: Link } & (
  /** `cased`: the letters of `OdtRecord.cased` it is, or a part of them; `file`: with those the file has (see `uncase`) */
  | { t: 'text'; s: string; props: Props; key: string; in: number; cased?: number; file?: string }
  /** a run with an object: `id` the element it is (0: made in the editor) */
  | { t: 'obj'; id: number; node: RNode }
  /** something that shows nothing (see `OdtConverter.point`) */
  | { t: 'point'; id: number }
  | { t: 'bookmark'; id: number; end: boolean; num: string; name?: string }
  | { t: 'comment'; at: 'start' | 'end' | 'ref'; num: number }
  /** a page number: `in` the element it is, as for text (0: made in the editor) */
  | { t: 'field'; kind: 'page-number' | 'page-count'; in: number }
  | { t: 'break'; column: boolean }
  /** the column break a paragraph starts with because its style says so */
  | { t: 'styled' }
  | { t: 'math'; tex: string }
)

/** a change no OpenDocument text can be written for (without losing it silently) */
export class CannotSave extends Error {}

const PAGE = /^\s*(PAGE|NUMPAGES)\b/

/** the atoms of a paragraph, in order; text written alike in one piece */
export function atomsOf(p: RNode): Atom[] {
  const out: Atom[] = []
  const text = (s: string, props: Props, id: number, link: Link | undefined, cased?: number) => {
    const key = propsKey(props)
    const last = out[out.length - 1]
    if (last?.t === 'text' && last.key === key && last.in === id && last.link === link && last.cased === cased) last.s += s
    else out.push({ t: 'text', s, props, key, in: id, link, cased })
  }
  const run = (r: RNode, link: Link | undefined) => {
    const id = getAttr(r, 'oeo:n')
    if (id === '0') {
      out.push({ t: 'styled' })
      return
    }
    if (id !== undefined) {
      out.push({ t: 'obj', id: Number(id), node: r, link })
      return
    }
    const rPr = kidOf(r, 'rPr')
    const props = propsOf(rPr)
    const within = markOf(rPr) ?? 0
    for (const c of kidsOf(r)) {
      const a = attrsOf(c)
      switch (local(c.q)) {
        case 'rPr':
        case 'lastRenderedPageBreak':
        case 'annotationRef':
          break
        case 't':
          text(textOf(c), props, within, link, markOf(rPr, 'oeo:t'))
          break
        case 'tab':
          text('\t', props, within, link)
          break
        case 'cr':
          text('\n', props, within, link)
          break
        case 'br':
          if (a.type === 'page' || a.type === 'column') out.push({ t: 'break', column: a.type === 'column' })
          else text('\n', props, within, link)
          break
        case 'softHyphen':
          text('\u00ad', props, within, link)
          break
        case 'noBreakHyphen':
          text('\u2011', props, within, link)
          break
        case 'sym': {
          const f = rootEl(parseRaw(`<w:rFonts w:ascii="${escAttr(a.font ?? '')}"/>`))!
          text(String.fromCharCode(parseInt(a.char ?? '20', 16) || 32), a.font ? new Map(props).set('rFonts', f) : props, within, link)
          break
        }
        case 'ruby': {
          // (one element of the file, as a field is: its text says which one, and whether it is still there)
          const said = (n: RNode): string => kidsOf(n).map((k) => (local(k.q) === 't' ? textOf(k) : local(k.q) === 'tab' ? '\t' : said(k))).join('')
          text(said(kidOf(c, 'rubyBase') ?? c), props, within, link)
          break
        }
        case 'commentReference':
          out.push({ t: 'comment', at: 'ref', num: Number(a.id) })
          break
        case 'drawing':
          out.push({ t: 'obj', id: 0, node: r, link })
          break
        default:
          throw new CannotSave(`The document has content that cannot be written to an OpenDocument file (${local(c.q)})`)
      }
    }
  }
  const walk = (n: RNode, link: Link | undefined) => {
    for (const c of kidsOf(n)) {
      const a = attrsOf(c)
      const id = Number(getAttr(c, 'oeo:n') ?? 0)
      switch (local(c.q)) {
        case 'r':
          run(c, link)
          break
        case 'hyperlink':
          walk(c, { id, rid: getAttr(c, 'r:id'), anchor: a.anchor })
          break
        case 'fldSimple': {
          const kind = PAGE.exec(a.instr ?? '')?.[1]
          if (kind) out.push({ t: 'field', kind: kind === 'PAGE' ? 'page-number' : 'page-count', in: markOf(kidOf(kidOf(c, 'r'), 'rPr')) ?? 0, link })
          else walk(c, link)
          break
        }
        case 'oMath':
        case 'oMathPara':
          // an equation that stands for a formula object of the file: the frame stays as it is
          if (!id) throw new CannotSave(`The document has content that cannot be written to an OpenDocument file (${local(c.q)})`)
          out.push({ t: 'point', id, link })
          break
        case 'permStart':
        case 'permEnd':
          out.push({ t: 'point', id, link })
          break
        case 'bookmarkStart':
        case 'bookmarkEnd':
          out.push({ t: 'bookmark', id, end: local(c.q) === 'bookmarkEnd', num: a.id ?? '', name: a.name, link })
          break
        case 'commentRangeStart':
        case 'commentRangeEnd':
          out.push({ t: 'comment', at: local(c.q) === 'commentRangeEnd' ? 'end' : 'start', num: Number(a.id), link })
          break
        case 'ins':
        case 'del':
        case 'moveFrom':
        case 'moveTo':
          throw new CannotSave('Changes tracked in the editor cannot be saved in an OpenDocument file: accept or reject them first')
        case 'oMath':
        case 'oMathPara':
          out.push({ t: 'math', tex: getAttr(c, 'tex', true) ?? mathText(c) })
          break
        case 'pPr':
        case 'proofErr':
          break
        default:
          walk(c, link)
      }
    }
  }
  walk(p, undefined)
  return out
}

const textOf = (n: RNode) => decodeEntities(n.c.filter((c): c is string => typeof c === 'string').join(''))
const mathText = (n: RNode): string => (/(^|:)t$/.test(n.q) ? textOf(n) : kidsOf(n).map(mathText).join(''))

// ---------------------------------------------------------------- writing

/** an element around a piece of content */
interface Wrap {
  key: string
  open: string
  /** its start tag from the second time on, without the ids only one element may have */
  again?: string
  close: string
}

type Token = { wraps: Wrap[] } & ({ text: string } | { xml: string; shows: boolean; spaceAfter?: boolean })

/** what the inline writer needs of the whole document */
export interface InlineHost {
  readonly rec: OdtRecord
  readonly sty: OdtStyles
  readonly styles: StyleWriter
  slice(n: ONode): string
  tag(n: ONode): string
  span(n: ONode): { s: number; e: number }
  text(from: number, to: number): string
  /** an element written once more: without the ids only one may have */
  copied(xml: string): string
  /** the atoms of a field of the source, as they were read */
  original(id: number): Atom[]
  /** whether the other half of a pair of marks (a bookmark's, a tracked change's) is gone */
  widowed(id: number): boolean
  /** whether a comment has a range (else it stands at a point) */
  ranged(num: number): boolean
  /** the annotation of a comment as it is now; `end`: the end of its range */
  comment(num: number, end: boolean): string
  hyperlink(link: Link): string | undefined
  /** a drawing made in the editor */
  picture(run: RNode): string
  /** a drawing of the source whose run changed, or a group of them of which other runs are left */
  redraw(id: number, runs: RNode[]): string
  /** the ids written so far: an element written again is a copy */
  readonly written: Set<number>
  /** the run context at the start of the paragraph of the source an element is in */
  contextOf(id: number): RunCtx
  warn(text: string): void
}

/** a piece of a paragraph between page breaks */
export interface Piece {
  xml: string
  /** the break before it */
  break?: 'page' | 'column'
}

/** the wrappers around an atom, outermost first, and the outermost element that is one whole */
export function around(rec: OdtRecord, a: Atom): { chain: number[]; whole?: number } {
  let id = a.t === 'text' || a.t === 'field' ? a.in : 'id' in a && a.id ? (rec.around.get(a.id) ?? 0) : a.t === 'comment' ? (rec.around.get((a.at === 'end' ? rec.comments[a.num]?.end : rec.comments[a.num]?.start) ?? 0) ?? 0) : 0
  const chain: number[] = []
  let whole: number | undefined
  for (let guard = 0; id && guard < 128; guard++) {
    chain.unshift(id)
    if (rec.whole.has(id)) whole = id
    id = rec.around.get(id) ?? 0
  }
  return whole === undefined ? { chain } : { chain: chain.slice(0, chain.indexOf(whole)), whole }
}

const linkKey = (l: Link | undefined) => (l ? (l.id ? `#${l.id}` : `${l.rid ?? ''}#${l.anchor ?? ''}`) : '')

/** what an atom says, to compare; `inLink`: the link it is in too */
export function atomKey(a: Atom, host: { ranged(num: number): boolean; widowed(id: number): boolean; commentKey(num: number): string }, inLink = true): string {
  const l = inLink ? linkKey(a.link) : ''
  switch (a.t) {
    case 'text':
      return `t${a.in}|${a.key}|${l}|${JSON.stringify(a.s)}`
    case 'obj':
      return `o${a.id}|${l}|${a.id ? serialize(a.node) : 'new'}`
    case 'point':
      return `p${a.id}${host.widowed(a.id) ? '!' : ''}`
    case 'bookmark':
      return `b${a.id}${a.end ? 'e' : 's'}${host.widowed(a.id) ? '!' : ''}`
    case 'comment':
      // (the reference of a comment with a range says nothing more)
      if (host.ranged(a.num)) return a.at === 'ref' ? '' : `c${a.at === 'end' ? 'e' : 's'}${a.num}${host.commentKey(a.num)}`
      return a.at === 'ref' ? `c${a.num}${host.commentKey(a.num)}` : 'c!'
    case 'field':
      return `f${a.in}|${a.kind}|${l}`
    case 'break':
      return a.column ? 'bc' : 'bp'
    case 'styled':
      return 'bs'
    default:
      return `m${a.tex}`
  }
}

export interface ParaCtx {
  /** the run properties text in the paragraph starts from */
  rc: RunCtx
  /** the paragraph style */
  style: string | undefined
}

/** The content of a paragraph, in pieces: a page break in it starts another paragraph. */
export function writeInline(host: InlineHost, atoms: Atom[], ctx: ParaCtx): Piece[] {
  const { rec, sty, styles } = host
  const pieces: Piece[] = []
  let tokens: Token[] = []
  let before: Piece['break']
  const lost = (l: string) => host.warn(`Some formatting (${l}) has no counterpart in an OpenDocument file and was not saved`)

  const wrapOf = (id: number): Wrap => {
    const n = rec.nodes[id]!
    const again = host.written.has(-id)
    host.written.add(-id)
    const tag = host.tag(n)
    return { key: `e${id}`, open: again ? host.copied(tag) : tag, again: host.copied(tag), close: `</${/^<([^\s/>]+)/.exec(tag)![1]}>` }
  }
  // (an element opened several times in one paragraph is a copy the second time only where it closed in between)
  const cache = new Map<number, Wrap>()
  const wrapFor = (id: number) => {
    let w = cache.get(id)
    if (!w) cache.set(id, (w = wrapOf(id)))
    return w
  }
  /** the elements around an atom that still stand, and the run context in them */
  const context = (chain: number[], link: Link | undefined, noSpans = false, rc = ctx.rc) => {
    const wraps: Wrap[] = []
    let linked = !link
    for (const id of chain) {
      const n = rec.nodes[id]!
      if (n.name === 'text:a' && rec.links.has(id)) {
        if (link?.id !== id) continue
        linked = true
      } else if (n.name === 'text:span' && noSpans) continue
      if (n.name === 'text:span' || n.name === 'text:a') rc = sty.span(rc, n.attrs['text:style-name'])
      wraps.push(wrapFor(id))
    }
    if (!linked && link) {
      if (link.id) {
        const n = rec.nodes[link.id]!
        rc = sty.span(rc, n.attrs['text:style-name'])
        wraps.unshift(wrapFor(link.id))
      } else {
        const open = host.hyperlink(link)
        if (open) wraps.unshift({ key: `l${open}`, open, close: '</text:a>' })
      }
    }
    return { wraps, rc }
  }
  /** the elements around text with some properties: those of the source it is in, then a style for what they do not give; `transform`: the fo:text-transform there */
  const forText = (chain: number[], link: Link | undefined, props: Props): { wraps: Wrap[]; transform?: string } => {
    const id = attrsOf(props.get('rStyle')).val
    let { wraps, rc } = context(chain, link)
    if (rc.rStyle !== id && chain.length) ({ wraps, rc } = context(chain, link, true))
    let named: ONode | undefined = rc.rStyleNode
    let parent: string | undefined
    if (id !== undefined && rc.rStyle !== id) {
      named = styles.styleOf('text', id)
      parent = named?.attrs['style:name']
      if (parent) rc = sty.span(rc, parent)
    }
    const was = styles.runProps(rc)
    const patch = textPatch(was, props, styles.under(ctx.style, named), styles.fonts, lost)
    const transform = patch['fo:text-transform'] ?? rc.transform
    if (parent === undefined && !Object.keys(patch).length) return { wraps, transform }
    const name = Object.values(patch).some((v) => v !== undefined) ? styles.text(patch, parent) : parent
    return { wraps: name === undefined ? wraps : [...wraps, { key: `s${name}`, open: `<text:span text:style-name="${escAttr(name)}">`, close: '</text:span>' }], transform }
  }
  /** an element of the source as it is (a copy when it was written already) */
  const element = (id: number): string => {
    const xml = host.slice(rec.nodes[id]!)
    if (!host.written.has(id)) {
      host.written.add(id)
      return xml
    }
    return host.copied(xml)
  }
  /** a field, or what else is one element, with the comments in it (`was`: what was read from it) as they are now */
  const wholeOf = (id: number, was: Atom[], now: Atom[]): string => {
    const again = host.written.has(id)
    const copied = (xml: string) => (again ? host.copied(xml) : xml)
    const at = host.span(rec.nodes[id]!)
    let out = ''
    let pos = at.s
    const put = (part: number | undefined, xml: string) => {
      const p = part === undefined ? undefined : host.span(rec.nodes[part]!)
      if (!p || p.s < pos) return
      out += copied(host.text(pos, p.s)) + xml
      pos = p.e
    }
    for (const a of was) {
      if (a.t === 'comment') {
        const of = rec.comments[a.num]
        // (the reference of a comment with a range is at its end)
        if (a.at === 'ref' && was.some((b) => b.t === 'comment' && b.at !== 'ref' && b.num === a.num)) continue
        const b = now.find((b) => b.t === 'comment' && b.at === a.at && rec.comments[b.num]?.start === of.start) as (Atom & { t: 'comment' }) | undefined
        put(a.at === 'end' ? of.end : of.start, b ? host.comment(b.num, a.at === 'end') : '')
      } else if (a.t === 'bookmark' && a.id && host.widowed(a.id)) put(a.id, again ? '' : collapsed(rec.nodes[a.id]!))
    }
    host.written.add(id)
    return out + copied(host.text(pos, at.e))
  }
  const flush = () => {
    pieces.push({ xml: render(tokens), break: before })
    tokens = []
  }

  /** the drawings from `list[i]` on that are one element of the source, written as it: the index after them */
  const drawing = (list: Atom[], i: number, chain: number[]): number => {
    const a = list[i] as Atom & { t: 'obj' }
    // (a group is several runs: those of it that stand together here; the same one again is a copy)
    const runs = [a.node]
    const seen = new Set([drawingId(a.node)])
    const parts = rec.parts.get(a.id)?.length ?? 1
    for (let k = i + 1; parts > 1 && k < list.length; k++) {
      const b = list[k]
      if (b.t !== 'obj' || b.id !== a.id || b.link !== a.link || seen.has(drawingId(b.node))) break
      seen.add(drawingId(b.node))
      runs.push(b.node)
    }
    if (!rec.loose.has(a.id)) {
      // (rows that repeat show it several times)
      const base = host.original(a.id).flatMap((b) => (b.t === 'obj' ? [serialize(b.node)] : []))
      const now = runs.map(serialize).join('\n')
      let same = false
      for (let k = 0; k < base.length && !same; k += parts) same = base.slice(k, k + parts).join('\n') === now
      tokens.push({ wraps: context(chain, a.link).wraps, xml: same ? element(a.id) : host.redraw(a.id, runs), shows: true })
      host.written.add(a.id)
    }
    return i + runs.length
  }
  const one = (a: Atom, chain: number[]) => {
    const raw = (xml: string, shows: boolean) => tokens.push({ wraps: context(chain, a.link).wraps, xml, shows })
    switch (a.t) {
      case 'text':
        if (a.s) {
          const { wraps, transform } = forText(chain, a.link, a.props)
          const cased = a.cased === undefined ? undefined : rec.cased[a.cased]
          tokens.push({ wraps, text: cased && a.file !== undefined && (transform === cased.transform || transform === 'uppercase') ? a.file : a.s })
        }
        break
      case 'obj':
        // (one of the source: see `drawing`)
        raw(host.picture(a.node), true)
        break
      case 'styled':
        break
      case 'point':
        // (a place marked twice, in a copy of the text, is marked once)
        if (host.written.has(a.id)) break
        if (a.id && !host.widowed(a.id)) raw(element(a.id), false)
        else if (a.id) raw(collapsed(rec.nodes[a.id]!), false)
        break
      case 'bookmark': {
        const n = a.id ? rec.nodes[a.id] : undefined
        if ((n?.name === 'text:bookmark' && a.end) || host.written.has(a.id)) break
        if (n) raw(host.widowed(a.id) ? collapsed(n) : element(a.id), false)
        else if (a.name && !a.end && !a.name.startsWith(TARGET_BOOKMARK)) raw(`<text:bookmark text:name="${escAttr(a.name)}"/>`, false)
        break
      }
      case 'comment':
        if ((a.at !== 'ref') === host.ranged(a.num)) raw(host.comment(a.num, a.at === 'end'), false)
        break
      case 'field': {
        const n = rec.nodes[a.in]
        raw(n?.name === `text:${a.kind}` ? element(a.in) : a.kind === 'page-number' ? '<text:page-number text:select-page="current">1</text:page-number>' : '<text:page-count>1</text:page-count>', true)
        break
      }
      case 'break':
        flush()
        before = a.column ? 'column' : 'page'
        break
      case 'math':
        host.warn('An equation pasted into the document was saved in the OpenDocument file as its text')
        tokens.push({ wraps: [], text: a.tex })
    }
  }

  const plain = { ranged: host.ranged.bind(host), widowed: () => false, commentKey: String }
  const keyOf = (a: Atom) => atomKey(a, plain, false)
  /** writes `list[i]`, and the drawings that are one with it: the index after them */
  const next = (list: Atom[], i: number, chain: number[]): number => {
    const a = list[i]
    if (a.t === 'obj' && a.id) return drawing(list, i, chain)
    one(a, chain)
    return i + 1
  }
  for (let i = 0; i < atoms.length; ) {
    const a = atoms[i]
    const { chain, whole } = around(rec, a)
    // (text typed next to a page number takes its properties, and with them its mark)
    const page = whole !== undefined && /^text:page-(number|count)$/.test(rec.nodes[whole]!.name) && host.original(whole).some((b) => b.t === 'field')
    if (whole === undefined || page) {
      i = page && a.t === 'text' ? (one({ ...a, in: 0 }, chain), i + 1) : next(atoms, i, chain)
      continue
    }
    // a field, or what else is one element: as it is while it shows what it showed
    let end = i + 1
    while (end < atoms.length && around(rec, atoms[end]).whole === whole) end++
    const group = atoms.slice(i, end)
    const link = atoms[i].link
    i = end
    const base = host.original(whole)
    const texts = (list: Atom[]) => (list.every((a) => a.t === 'text') ? list.map((a) => (a as Atom & { t: 'text' }).s).join('') : undefined)
    const [was, now] = [texts(base), texts(group)]
    const n = rec.nodes[whole]!
    const put = (props?: Props) => {
      // (in another paragraph than it was in, it keeps the look it had there)
      const { wraps } = forText(chain, link, props ?? styles.runProps(context(chain, link, false, host.contextOf(whole)).rc))
      const shown = was ?? ''
      tokens.push({ wraps, xml: wholeOf(whole, base, group), shows: true, spaceAfter: shown.endsWith(' ') })
    }
    // (its comments may have changed, or be gone)
    const shows = (list: Atom[]) => {
      const out: Atom[] = []
      for (const a of list) {
        const last = out[out.length - 1]
        if (a.t === 'text' && last?.t === 'text' && last.key === a.key && last.in === a.in) out[out.length - 1] = { ...last, s: last.s + a.s }
        else if (a.t !== 'comment') out.push(a)
      }
      return out.map(keyOf).join('\n')
    }
    if (shows(group) === shows(base)) {
      put()
      continue
    }
    const [only] = group
    if (n.name === 'text:ruby' && only.t === 'text' && group.length === 1 && base.length === 1 && was === now) {
      // (another look for all of it, set on the element)
      put(only.props)
      continue
    }
    const first = group.find((a) => a.t === 'text') as (Atom & { t: 'text' }) | undefined
    const flat = !children(n).some((k) => k.name !== 'text:s' && k.name !== 'text:tab')
    const oneLook = first && group.every((a) => a.t === 'text' && a.key === first.key)
    if (was && now !== undefined && first && oneLook && flat && now.includes(was) && (now.startsWith(was) || now.endsWith(was))) {
      // text typed next to a field takes the properties of the field's: it is not the field's
      const at = now.startsWith(was) ? 0 : now.length - was.length
      const rest = (s: string) => s && tokens.push({ wraps: forText(chain, link, first.props).wraps, text: s })
      rest(now.slice(0, at))
      const same = first.key === (base[0] as Atom & { t: 'text' }).key
      put(same ? undefined : first.props)
      rest(now.slice(at + was.length))
      continue
    }
    host.warn('A field whose text was changed was saved as plain text')
    const loose = group.map((a): Atom => (a.t === 'text' ? { ...a, in: 0 } : a))
    for (let k = 0; k < loose.length; ) k = next(loose, k, chain)
  }
  flush()
  return pieces
}

/** letters to compare one by one, at most: a text edited in more places than that is saved as it is shown there */
const MOST_CELLS = 4_000_000

/**
 * What is left of letters the file shows in another case, and what was typed among them (`list`: the pieces of the
 * document, in order), with the file's letters where they still stand: the longest row of them that both have.
 */
export function uncase({ text, shown }: Cased, list: (Atom & { t: 'text' })[], first: boolean): void {
  const now = [...list.map((a) => a.s).join('')]
  const [was, file] = [[...shown], [...text]]
  // (a letter that became two, as İ does: which is which is not known)
  if (was.length !== file.length) {
    for (const a of list) a.file = a.s.replace(shown, () => text)
    return
  }
  // (what is typed joins the text before it: only at the start of a paragraph it can stand before the letters)
  const ahead = now.length - was.length
  const back = first && ahead > 0 && now.slice(ahead).join('') === shown
  let a = 0
  while (!back && a < Math.min(now.length, was.length) && now[a] === was[a]) now[a] = file[a++]
  let b = 0
  while (b < Math.min(now.length, was.length) - a && now[now.length - 1 - b] === was[was.length - 1 - b]) now[now.length - 1 - b] = file[file.length - 1 - b++]
  const [n, m] = [now.length - a - b, was.length - a - b]
  if (n > 0 && m > 0 && n * m <= MOST_CELLS) {
    // the length of the longest row from each place on
    const rest = new Uint16Array((n + 1) * (m + 1))
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) rest[i * (m + 1) + j] = now[a + i] === was[a + j] ? rest[(i + 1) * (m + 1) + j + 1] + 1 : Math.max(rest[(i + 1) * (m + 1) + j], rest[i * (m + 1) + j + 1])
    for (let i = 0, j = 0; i < n && j < m; ) {
      if (now[a + i] === was[a + j]) now[a + i++] = file[a + j++]
      else if (rest[(i + 1) * (m + 1) + j] >= rest[i * (m + 1) + j + 1]) i++
      else j++
    }
  }
  let at = 0
  for (const x of list) {
    const end = at + [...x.s].length
    x.file = now.slice(at, end).join('')
    at = end
  }
}

/** half of a pair of marks whose other half went with the text it was in: a point, where there is such an element */
function collapsed(n: ONode): string {
  const m = /^text:(bookmark|reference-mark)-(start|end)$/.exec(n.name)
  return m ? `<text:${m[1]} text:name="${escAttr(n.attrs['text:name'] ?? '')}"/>` : ''
}

/** carriage returns and lone surrogate halves, which XML cannot hold as they are */
const UNCLEAN = /\r|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g

/** the pieces of content with the elements around them; spaces that a reader would drop as text:s */
function render(tokens: Token[]): string {
  // whether something shows after each token (spaces at the end of a paragraph are dropped as those at its start)
  const after: boolean[] = []
  let shows = false
  for (let i = tokens.length - 1; i >= 0; i--) {
    after[i] = shows
    const t = tokens[i]
    if ('text' in t ? /[^ ]/.test(t.text) : t.shows) shows = true
  }
  let out = ''
  let space = true
  const open: Wrap[] = []
  tokens.forEach((t, i) => {
    let k = 0
    while (k < open.length && k < t.wraps.length && open[k].key === t.wraps[k].key) k++
    while (open.length > k) out += open.pop()!.close
    for (const w of t.wraps.slice(k)) {
      out += w.open
      open.push(w)
      w.open = w.again ?? w.open
    }
    if ('xml' in t) {
      out += t.xml
      if (t.shows) space = !!t.spaceAfter
      return
    }
    const text = t.text.replace(UNCLEAN, '')
    for (const m of text.matchAll(/ +|\t|\n|[^ \t\n]+/g)) {
      const s = m[0]
      if (s === '\t') {
        out += '<text:tab/>'
        space = false
      } else if (s === '\n') {
        out += '<text:line-break/>'
        space = true
      } else if (s[0] === ' ') {
        let n = s.length
        if (!space && (after[i] || m.index + n < text.length)) {
          out += ' '
          n--
          space = true
        }
        // (a reader takes at most 1000 spaces from one element)
        for (; n > 0; n -= 1000) {
          out += n === 1 ? '<text:s/>' : `<text:s text:c="${Math.min(n, 1000)}"/>`
          space = false
        }
      } else {
        out += escText(s)
        space = false
      }
    }
  })
  while (open.length) out += open.pop()!.close
  return out
}

// ---------------------------------------------------------------- drawings

const emuPt = (v: string | undefined) => `${Math.round(Number(v) / 12.7) / 1000}pt`

/** the number of a drawing in the document */
export const drawingId = (run: RNode) => attrsOf(kidOf(kidsOf(kidOf(run, 'drawing'))[0], 'docPr')).id

/** the size, description and picture of a drawing run */
export function drawingOf(run: RNode): { w: string; h: string; descr?: string; rid?: string; fill?: string; name?: string } | undefined {
  const drawing = kidOf(run, 'drawing')
  const box = kidsOf(drawing)[0]
  const ext = attrsOf(kidOf(box, 'extent'))
  if (!box || !ext.cx || !ext.cy) return undefined
  const pr = attrsOf(kidOf(box, 'docPr'))
  let rid: string | undefined
  // (the picture a shape is filled with is part of its look, not a picture that stands there)
  let fill: string | undefined
  const walk = (n: RNode) => {
    for (const c of kidsOf(n)) {
      if (c.q === 'a:blipFill') {
        fill ??= attrsOf(kidOf(c, 'blip')).embed
        continue
      }
      if (local(c.q) === 'blip') rid ??= attrsOf(c).embed
      walk(c)
    }
  }
  walk(box)
  return { w: emuPt(ext.cx), h: emuPt(ext.cy), descr: pr.descr, rid, fill, name: pr.name }
}

/** the XML of a draw:frame (or shape) of the source with another size, description or picture (`href`) */
export function redrawn(xml: string, was: RNode, now: RNode, href: string | undefined): string | undefined {
  const [a, b] = [drawingOf(was), drawingOf(now)]
  const nodes = parseRaw(xml)
  let frame = rootEl(nodes)
  while (frame && (frame.q === 'draw:a' || frame.q === 'draw:g')) {
    const inner = kidsOf(frame).filter((c) => c.q.startsWith('draw:'))
    if (inner.length !== 1) return undefined
    frame = inner[0]
  }
  // (the picture of a fill is named by the style of the shape: another one is not written)
  if (!a || !b || !frame || a.fill !== b.fill) return undefined
  if (a.w !== b.w || a.h !== b.h) {
    setAttr(frame, 'svg:width', b.w)
    setAttr(frame, 'svg:height', b.h)
    for (const k of ['style:rel-width', 'style:rel-height', 'fo:min-width', 'fo:min-height']) setAttr(frame, k, undefined)
  }
  if (a.descr !== b.descr) {
    frame.c = frame.c.filter((c) => !(isNode(c) && c.q === 'svg:desc'))
    if (b.descr) {
      // (after the title, the last of a frame's children but for its contour)
      const at = frame.c.findIndex((c) => isNode(c) && (c.q === 'draw:contour-polygon' || c.q === 'draw:contour-path'))
      frame.c.splice(at < 0 ? frame.c.length : at, 0, { q: 'svg:desc', a: '', c: [escText(b.descr)], self: false })
    } else frame.c = frame.c.filter((c) => !(isNode(c) && c.q === 'svg:title'))
    frame.self = false
  }
  if (a.rid !== b.rid) {
    if (!href) return undefined
    const at = frame.c.findIndex((c) => isNode(c) && c.q === 'draw:image')
    if (at < 0) return undefined
    frame.c = frame.c.filter((c, i) => i <= at || !(isNode(c) && c.q === 'draw:image'))
    frame.c[at] = rootEl(parseRaw(imageXml(href)))!
  }
  return serialize(nodes)
}

export const imageXml = (href: string) => `<draw:image xlink:href="${escAttr(href)}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`
