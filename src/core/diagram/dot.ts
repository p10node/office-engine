/**
 * Graphviz DOT: graphs, digraphs, subgraphs and clusters, default attributes, edge chains, rank=same, record and
 * HTML-like labels (as text). Laid out by the layered layout, like `dot`.
 * https://graphviz.org/doc/info/lang.html
 */
import { GraphBuilder, MAX_EDGES, renderGraph, tooLarge, type Dir, type GEdge, type GNode, type Graph, type Head, type NodeStyle, type Rendered, type Section, type Shape } from './graph'
import { color, DiagramError } from './svg'
import { dict } from '../dict'

type Tok = { t: 'id' | 'str' | 'html' | 'p'; v: string; pos: number }

/** a syntax error, with the 1-based line of the character at `pos` */
function dotError(src: string, pos: number, what: string): DiagramError {
  let line = 1
  for (let k = src.indexOf('\n'); k >= 0 && k < pos; k = src.indexOf('\n', k + 1)) line++
  return new DiagramError(`Graphviz DOT, line ${line}: ${what}`)
}

function tokenize(src: string): Tok[] {
  const out: Tok[] = []
  const n = src.length
  let i = 0
  let lineStart = true
  while (i < n) {
    const c = src[i]
    if (c === '\n') {
      lineStart = true
      i++
      continue
    }
    if (c === ' ' || c === '\t' || c === '\r' || c === '﻿') {
      i++
      continue
    }
    if (lineStart && c === '#') {
      while (i < n && src[i] !== '\n') i++
      continue
    }
    lineStart = false
    if (c === '/' && src[i + 1] === '/') {
      while (i < n && src[i] !== '\n') i++
      continue
    }
    if (c === '/' && src[i + 1] === '*') {
      const e = src.indexOf('*/', i + 2)
      if (e < 0) throw dotError(src, i, 'unterminated comment')
      i = e + 2
      continue
    }
    if (c === '"') {
      let v = ''
      const at = i
      i++
      while (i < n && src[i] !== '"') {
        if (src[i] === '\\' && src[i + 1] === '"') {
          v += '"'
          i += 2
        } else if (src[i] === '\\' && src[i + 1] === '\\') {
          // an escaped backslash, kept as written: the quote after `"C:\\"` ends the string
          v += '\\\\'
          i += 2
        } else if (src[i] === '\\' && src[i + 1] === '\n') i += 2
        else v += src[i++]
      }
      if (i >= n) throw dotError(src, at, 'unterminated string')
      i++
      // "a" + "b"
      const prev = out[out.length - 1]
      const plus = out[out.length - 2]
      if (prev?.t === 'p' && prev.v === '+' && plus?.t === 'str') {
        out.pop()
        plus.v += v
      } else out.push({ t: 'str', v, pos: at })
      continue
    }
    if (c === '<') {
      let depth = 0
      const s = i
      for (; i < n; i++) {
        if (src[i] === '<') depth++
        else if (src[i] === '>' && --depth === 0) break
      }
      if (i >= n) throw dotError(src, s, 'unterminated <…> label')
      out.push({ t: 'html', v: src.slice(s + 1, i), pos: s })
      i++
      continue
    }
    if (c === '-' && (src[i + 1] === '>' || src[i + 1] === '-')) {
      out.push({ t: 'p', v: src.slice(i, i + 2), pos: i })
      i += 2
      continue
    }
    if ('{}[]=;,:+'.includes(c)) {
      out.push({ t: 'p', v: c, pos: i })
      i++
      continue
    }
    const m = /^(-?(?:\.\d+|\d+(?:\.\d*)?)|[A-Za-z_\u0080-￿][\w\u0080-￿]*)/.exec(src.slice(i, i + 256))
    if (!m) throw dotError(src, i, `unexpected “${c}”`)
    out.push({ t: 'id', v: m[0], pos: i })
    i += m[0].length
  }
  return out
}

interface Scope {
  node: Record<string, string>
  edge: Record<string, string>
  cluster?: string
  members: Set<string>
  name?: string
}

const SHAPES: Record<string, Shape> = dict({
  box: 'rect', rect: 'rect', rectangle: 'rect', square: 'rect', msquare: 'rect', ellipse: 'ellipse', oval: 'ellipse', egg: 'ellipse', circle: 'circle',
  doublecircle: 'doublecircle', point: 'point', plaintext: 'none', plain: 'none', none: 'none', underline: 'none', diamond: 'diamond', mdiamond: 'diamond',
  hexagon: 'hexagon', octagon: 'octagon', doubleoctagon: 'octagon', tripleoctagon: 'octagon', triangle: 'triangle', invtriangle: 'triangle', parallelogram: 'lean-r',
  trapezium: 'trap-b', invtrapezium: 'trap-t', house: 'trap-b', invhouse: 'trap-t', cylinder: 'cylinder', note: 'note', tab: 'folder', folder: 'folder', box3d: 'box3d',
  component: 'component', cds: 'flag', larrow: 'flag', rarrow: 'flag', lpromoter: 'flag', rpromoter: 'flag', star: 'circle', record: 'rect', mrecord: 'round', underlinebox: 'rect',
})

const ARROWS: Record<string, Head> = dict({
  normal: 'arrow', inv: 'arrow', empty: 'triangle', onormal: 'triangle', invempty: 'triangle', oinv: 'triangle', vee: 'open', open: 'open', halfopen: 'open',
  diamond: 'diamond', odiamond: 'odiamond', ediamond: 'odiamond', box: 'diamond', obox: 'odiamond', dot: 'circle', odot: 'ocircle', invdot: 'circle', invodot: 'ocircle',
  none: 'none', crow: 'many', tee: 'one', curve: 'open', icurve: 'open',
})

function arrow(v: string | undefined, dflt: Head): Head {
  if (!v) return dflt
  const k = v.toLowerCase().replace(/^[lr](?=[a-z])/, '')
  return ARROWS[k] ?? ARROWS[k.replace(/^o/, '')] ?? dflt
}

/**
 * The numbered shades of X11's `rgb.txt`, which is Graphviz's default color scheme: a name and the four colors of
 * name1 … name4. (The greys, gray0 … gray100, are a formula.)
 */
const X11 = `
antiquewhite ffefdbeedfcccdc0b08b8378 aquamarine 7fffd476eec666cdaa458b74 azure f0ffffe0eeeec1cdcd838b8b bisque ffe4c4eed5b7cdb79e8b7d6b
blue 0000ff0000ee0000cd00008b brown ff4040ee3b3bcd33338b2323 burlywood ffd39beec591cdaa7d8b7355 cadetblue 98f5ff8ee5ee7ac5cd53868b
chartreuse 7fff0076ee0066cd00458b00 chocolate ff7f24ee7621cd661d8b4513 coral ff7256ee6a50cd5b458b3e2f cornsilk fff8dceee8cdcdc8b18b8878
cyan 00ffff00eeee00cdcd008b8b darkgoldenrod ffb90feead0ecd950c8b6508 darkolivegreen caff70bcee68a2cd5a6e8b3d darkorange ff7f00ee7600cd66008b4500
darkorchid bf3effb23aee9a32cd68228b darkseagreen c1ffc1b4eeb49bcd9b698b69 darkslategray 97ffff8deeee79cdcd528b8b deeppink ff1493ee1289cd10768b0a50
deepskyblue 00bfff00b2ee009acd00688b dodgerblue 1e90ff1c86ee1874cd104e8b firebrick ff3030ee2c2ccd26268b1a1a gold ffd700eec900cdad008b7500
goldenrod ffc125eeb422cd9b1d8b6914 green 00ff0000ee0000cd00008b00 honeydew f0fff0e0eee0c1cdc1838b83 hotpink ff6eb4ee6aa7cd60908b3a62
indianred ff6a6aee6363cd55558b3a3a ivory fffff0eeeee0cdcdc18b8b83 khaki fff68feee685cdc6738b864e lavenderblush fff0f5eee0e5cdc1c58b8386
lemonchiffon fffacdeee9bfcdc9a58b8970 lightblue bfefffb2dfee9ac0cd68838b lightcyan e0ffffd1eeeeb4cdcd7a8b8b lightgoldenrod ffec8beedc82cdbe708b814c
lightpink ffaeb9eea2adcd8c958b5f65 lightsalmon ffa07aee9572cd81628b5742 lightskyblue b0e2ffa4d3ee8db6cd607b8b lightsteelblue cae1ffbcd2eea2b5cd6e7b8b
lightyellow ffffe0eeeed1cdcdb48b8b7a magenta ff00ffee00eecd00cd8b008b maroon ff34b3ee30a7cd29908b1c62 mediumorchid e066ffd15feeb452cd7a378b
mediumpurple ab82ff9f79ee8968cd5d478b mistyrose ffe4e1eed5d2cdb7b58b7d7b navajowhite ffdeadeecfa1cdb38b8b795e olivedrab c0ff3eb3ee3a9acd32698b22
orange ffa500ee9a00cd85008b5a00 orangered ff4500ee4000cd37008b2500 orchid ff83faee7ae9cd69c98b4789 palegreen 9aff9a90ee907ccd7c548b54
paleturquoise bbffffaeeeee96cdcd668b8b palevioletred ff82abee799fcd68898b475d peachpuff ffdab9eecbadcdaf958b7765 pink ffb5c5eea9b8cd919e8b636c
plum ffbbffeeaeeecd96cd8b668b purple 9b30ff912cee7d26cd551a8b red ff0000ee0000cd00008b0000 rosybrown ffc1c1eeb4b4cd9b9b8b6969
royalblue 4876ff436eee3a5fcd27408b salmon ff8c69ee8262cd70548b4c39 seagreen 54ff9f4eee9443cd802e8b57 seashell fff5eeeee5decdc5bf8b8682
sienna ff8247ee7942cd68398b4726 skyblue 87ceff7ec0ee6ca6cd4a708b slateblue 836fff7a67ee6959cd473c8b slategray c6e2ffb9d3ee9fb6cd6c7b8b
snow fffafaeee9e9cdc9c98b8989 springgreen 00ff7f00ee7600cd66008b45 steelblue 63b8ff5cacee4f94cd36648b tan ffa54fee9a49cd853f8b5a2b
thistle ffe1ffeed2eecdb5cd8b7b8b tomato ff6347ee5c42cd4f398b3626 turquoise 00f5ff00e5ee00c5cd00868b violetred ff3e96ee3a8ccd32788b2252
wheat ffe7baeed8aecdba968b7e66 yellow ffff00eeee00cdcd008b8b00
`
const SHADES: Record<string, string> = dict(Object.fromEntries([...X11.matchAll(/([a-z]+) ([0-9a-f]{24})/g)].map((m) => [m[1], m[2]])))

/** a Graphviz color: names, #rgb(a), "H S V" or "H,S,V"; the first of a color list */
function dotColor(v: string | undefined): string | undefined {
  if (!v) return undefined
  const first = v.split(/[:;]/)[0].trim()
  const hsv = /^([\d.]+)[ ,]+([\d.]+)[ ,]+([\d.]+)$/.exec(first)
  if (hsv) {
    const [h, s, b] = [Number(hsv[1]), Number(hsv[2]), Number(hsv[3])]
    const f = (k: number) => {
      const x = (k + h * 6) % 6
      return Math.round((b - b * s * Math.max(0, Math.min(x, 4 - x, 1))) * 255)
    }
    return '#' + [f(5), f(3), f(1)].map((x) => x.toString(16).padStart(2, '0')).join('')
  }
  const name = first.replace(/^\/\w+\//, '').toLowerCase()
  // X11 grey levels (gray0 … gray100) and numbered shades (red3); another numbered name as its base color
  const g = /^gr[ae]y(\d{1,3})$/.exec(name)
  if (g) {
    const x = Math.round((Math.min(100, Number(g[1])) * 255) / 100)
      .toString(16)
      .padStart(2, '0')
    return `#${x}${x}${x}`
  }
  const shade = /^([a-z]+)([1-4])$/.exec(name)
  const all = shade && SHADES[shade[1]]
  if (all) return '#' + all.slice((Number(shade[2]) - 1) * 6, Number(shade[2]) * 6)
  return color(/^[a-z]+\d+$/.test(name) ? name.replace(/\d+$/, '') : name)
}

/**
 * Before a value written between `<` and `>` without quotes, which is HTML (`label="<init>"` is text): a character no
 * picture holds, as the two of `MARKS`.
 */
const HTML = '\u0003'

/** the text of an HTML label: its lines are parted by tags, and of the escapes it has the names alone */
const htmlLabel = (v: string, name: Name): string =>
  decodeEntities(
    v
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/tr>/gi, '\n')
      .replace(/<\/td>\s*<td/gi, '  <td')
      .replace(/<[^>]+>/g, ''),
  )
    .replace(/\\([\s\S])/g, (all, c: string) => (c === '\\' ? c : name(c) ?? all))
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean)
    .join('\n')

/** the entities Graphviz knows by name, those of HTML 4: runs of them in the order of their characters, each behind its first one in hex */
const ENTITIES = new Map(
  (
    '22 quot|26 amp apos|3c lt|3e gt|a0 nbsp iexcl cent pound curren yen brvbar sect uml copy ordf laquo not shy reg macr deg plusmn sup2 sup3 acute micro ' +
    'para middot cedil sup1 ordm raquo frac14 frac12 frac34 iquest Agrave Aacute Acirc Atilde Auml Aring AElig Ccedil Egrave Eacute Ecirc Euml Igrave ' +
    'Iacute Icirc Iuml ETH Ntilde Ograve Oacute Ocirc Otilde Ouml times Oslash Ugrave Uacute Ucirc Uuml Yacute THORN szlig agrave aacute acirc atilde auml ' +
    'aring aelig ccedil egrave eacute ecirc euml igrave iacute icirc iuml eth ntilde ograve oacute ocirc otilde ouml divide oslash ugrave uacute ucirc ' +
    'uuml yacute thorn yuml|152 OElig oelig|160 Scaron scaron|178 Yuml|192 fnof|2c6 circ|2dc tilde|391 Alpha Beta Gamma Delta Epsilon Zeta Eta Theta Iota ' +
    'Kappa Lambda Mu Nu Xi Omicron Pi Rho|3a3 Sigma Tau Upsilon Phi Chi Psi Omega|3b1 alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu ' +
    'nu xi omicron pi rho sigmaf sigma tau upsilon phi chi psi omega|3d1 thetasym upsih|3d6 piv|2002 ensp emsp|2009 thinsp|200c zwnj zwj lrm rlm|2013 ' +
    'ndash mdash|2018 lsquo rsquo sbquo|201c ldquo rdquo bdquo|2020 dagger Dagger bull|2026 hellip|2030 permil|2032 prime Prime|2039 lsaquo rsaquo|203e ' +
    'oline|2044 frasl|20ac euro|2111 image|2118 weierp|211c real|2122 trade|2135 alefsym|2190 larr uarr rarr darr harr|21b5 crarr|21d0 lArr uArr rArr dArr ' +
    'hArr|2200 forall|2202 part exist|2205 empty|2207 nabla isin notin|220b ni|220f prod|2211 sum minus|2217 lowast|221a radic|221d prop infin|2220 ' +
    'ang|2227 and or cap cup int|2234 there4|223c sim|2245 cong|2248 asymp|2260 ne equiv|2264 le ge|2282 sub sup nsub|2286 sube supe|2295 oplus|2297 ' +
    'otimes|22a5 perp|22c5 sdot|2308 lceil rceil lfloor rfloor|2329 lang rang|25ca loz|2660 spades|2663 clubs|2665 hearts diams'
  )
    .split('|')
    .flatMap((run) => {
      const [first, ...names] = run.split(' ')
      return names.map((name, k): [string, string] => [name, String.fromCodePoint(parseInt(first, 16) + k)])
    }),
)

/** Graphviz decodes HTML entities (&lt; &beta; &#38; &#x26; …) in every label before it looks at escapes or record syntax */
function decodeEntities(v: string, record = false): string {
  return v.replace(/&(?:#(\d+)|#[xX]([0-9a-fA-F]+)|([a-zA-Z]\w*));/g, (m, d?: string, h?: string, name?: string) => {
    const cp = d ? Number(d) : h ? parseInt(h, 16) : NaN
    const ch = !Number.isNaN(cp) ? (cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : m) : ENTITIES.get(name!) ?? m
    // in a record an entity is text, never syntax: `&lt;` must not open a port
    return record && '{}|<>'.includes(ch) ? `\\${ch}` : ch
  })
}

/** marks, at the end of a line of a label, the side `\l` or `\r` puts it to (the characters are none a picture holds) */
const LEFT = '\u0001'
const RIGHT = '\u0002'
const MARKS = /[\u0001\u0002]/g

type Align = 'l' | 'c' | 'r'

/** the lines of a label and the side of each; no `align` when all are centered. A break at the end adds no line. */
function justified(v: string): { text: string; align?: Align[] } {
  const lines = v.replace(/\n$/, '').split('\n')
  const align = lines.map((l): Align => (l.endsWith(LEFT) ? 'l' : l.endsWith(RIGHT) ? 'r' : 'c'))
  return { text: lines.join('\n').replace(MARKS, ''), ...(align.some((a) => a !== 'c') ? { align } : {}) }
}

/** what `\n`, `\l` and `\r` put into a label: a line break, with its side */
const lineEnd = (c: string) => (c === 'l' ? LEFT : c === 'r' ? RIGHT : '') + '\n'

/**
 * What `\N`, `\G`, `\T`, `\H` and `\E` stand for in the labels of a thing: the name of the node, of the graph, of the two
 * ends of the edge, and the edge itself. https://graphviz.org/docs/attr-types/escString/
 */
type Name = (c: string) => string | undefined

/** characters the names may put into the labels of a text, over those it is written with: `\N` a thousand times is short */
const MAX_NAMES = 4_000_000

/** text of a label without names: \n \l \r line breaks, still marked with their side */
const unescaped = (v: string): string =>
  decodeEntities(v)
    .replace(MARKS, '')
    .replace(/\\([\s\S])/g, (_, c: string) => (c === 'n' || c === 'l' || c === 'r' ? lineEnd(c) : c))

/** text of a label: the names are put in first, so that the `\n` and the `&amp;` in one are read as those around it */
const escaped = (v: string, name: Name): string => unescaped(v.replace(/\\([\s\S])/g, (all, c: string) => name(c) ?? all))

/** text of a label where its lines are centered whatever ends them (edges, graphs, clusters) */
const plainLabel = (v: string, name: Name): string => (v.startsWith(HTML) ? htmlLabel(v.slice(1), name) : justified(escaped(v, name)).text)

/** a record label's field tree: a string is a cell, an array a `{ }` group (which runs the other way) */
type RecField = string | RecField[]

/** without the spaces and tabs at its ends (a pattern for the end takes the square of a long run inside) */
function trimBlanks(s: string): string {
  let a = 0
  let z = s.length
  while (s[a] === ' ' || s[a] === '\t') a++
  while (z > a && (s[z - 1] === ' ' || s[z - 1] === '\t')) z--
  return s.slice(a, z)
}

/**
 * "<f0> a|{b|<p> c}|": every `|` makes a field even when it is empty, `<port>` is dropped, `{ }` nests, and
 * `\{ \} \| \< \>` and `\ ` escape. Entities are decoded first, as Graphviz does.
 */
function parseRecord(v: string, name: Name): RecField[] {
  const s = decodeEntities(v, true).replace(MARKS, '')
  const SP = '\ue000' // an escaped space survives trimming
  let i = 0
  const level = (): RecField[] => {
    const out: RecField[] = []
    let text = ''
    let group: RecField[] | null = null
    const end = () => {
      // (a break at the end of a field adds no line)
      out.push(group ?? trimBlanks(text).replace(/\n$/, '').split(SP).join(' '))
      text = ''
      group = null
    }
    while (i < s.length) {
      const c = s[i++]
      if (c === '\\' && i < s.length) {
        const e = s[i++]
        const known = name(e)
        text += e === 'n' || e === 'l' || e === 'r' ? lineEnd(e) : known !== undefined ? unescaped(known) : e === ' ' ? SP : e
      } else if (c === '{') group = level()
      else if (c === '}') break
      else if (c === '|') end()
      else if (c === '<') {
        const close = s.indexOf('>', i)
        i = close < 0 ? s.length : close + 1
      } else if (!group) text += c
    }
    end()
    return out
  }
  return level()
}

const recLines = (f: RecField): string[] => (typeof f === 'string' ? f.split('\n') : f.flatMap(recLines))

/** rows of cells without their marks, with the side of each cell where one has one */
function rowsOf(rows: string[][]): Pick<Section, 'rows' | 'align'> {
  const align = rows.map((r) => r.map((c): Align | undefined => (c.endsWith(LEFT) ? 'l' : c.endsWith(RIGHT) ? 'r' : undefined)))
  return { rows: rows.map((r) => r.map((c) => c.replace(MARKS, ''))), ...(align.some((r) => r.some(Boolean)) ? { align } : {}) }
}

/** fields side by side (a row of cells, taller cells spilling over several rows) or stacked (one section each) */
function recordSections(fields: RecField[], across: boolean): Section[] {
  if (!across) return fields.flatMap((f) => (typeof f === 'string' ? [{ ...rowsOf(f.split('\n').map((t) => [t])), center: true }] : recordSections(f, true)))
  const cols = fields.map(recLines)
  const height = Math.max(...cols.map((c) => c.length))
  return [{ ...rowsOf(Array.from({ length: height }, (_, r) => cols.map((c) => c[r] ?? ''))), grid: true }]
}

export function parseDot(src: string): Graph[] {
  const toks = tokenize(src)
  let p = 0
  const peek = (k = 0) => toks[p + k]
  const isP = (v: string, k = 0) => peek(k)?.t === 'p' && peek(k).v === v
  const eat = (v: string) => {
    if (isP(v)) {
      p++
      return true
    }
    return false
  }
  const kw = (v: string) => peek()?.t === 'id' && peek().v.toLowerCase() === v
  const graphs: Graph[] = []
  const err = (t: Tok | undefined, what: string) => dotError(src, t?.pos ?? src.length, what)
  let room = src.length + MAX_NAMES
  const named = (names: Record<string, string>): Name => (c) => {
    const name = names[c]
    if (name !== undefined && (room -= name.length) < 0) throw new DiagramError('The labels of the diagram are too long to draw')
    return name
  }
  while (p < toks.length) {
    const strict = kw('strict')
    if (strict) p++
    if (!kw('graph') && !kw('digraph')) throw err(peek(), `“graph” or “digraph” expected, found “${peek()?.v ?? 'end of text'}”`)
    const directed = peek().v.toLowerCase() === 'digraph'
    p++
    const name = peek()?.t !== 'p' ? toks[p++].v : ''
    if (!eat('{')) throw err(peek(), '“{” expected after the graph name')
    const b = new GraphBuilder('TB', 'ellipse')
    const nodeAttrs = new Map<string, Record<string, string>>()
    const edges: { e: GEdge; attrs: Record<string, string> }[] = []
    const same: string[][] = []
    let anon = 0
    const graphAttrs: Record<string, string> = {}
    const clusterAttrs = new Map<string, Record<string, string>>()

    const attrList = (): Record<string, string> => {
      const a: Record<string, string> = {}
      while (eat('[')) {
        const open = toks[p - 1]
        while (p < toks.length && !isP(']')) {
          const k = toks[p++]
          if (k.t === 'p') {
            if (k.v === '}' || k.v === '{' || k.v === '[' || k.v === '->') throw err(k, `“]” expected, found “${k.v}”`)
            continue
          }
          if (eat('=')) {
            const v = toks[p++]
            if (!v || v.t === 'p') throw err(v ?? k, `a value expected after “${k.v} =”`)
            a[k.v.toLowerCase()] = v.t === 'html' ? HTML + v.v : v.v
          } else a[k.v.toLowerCase()] = 'true'
        }
        if (!eat(']')) throw err(open, '“[” is never closed (“]” expected)')
      }
      return a
    }
    const nodeRef = (scope: Scope): string => {
      const id = toks[p++].v
      // port: a:p or a:p:n
      while (isP(':')) p += 2
      if (!nodeAttrs.has(id)) {
        nodeAttrs.set(id, { ...scope.node })
        b.node(id, {}, scope.cluster)
      } else if (scope.cluster && b.get(id) && b.get(id)!.cluster === undefined) b.get(id)!.cluster = scope.cluster
      scope.members.add(id)
      return id
    }
    /** is the token after the comma one more node? (a comma also ends a statement: `a, rank=same`, `a, node […]`) */
    const another = () => {
      const t = peek(1)
      return isP(',') && !!t && t.t !== 'p' && !isP('=', 2) && !(t.t === 'id' && /^(subgraph|graph|node|edge)$/i.test(t.v))
    }
    const nodeList = (scope: Scope): string[] => {
      const ids = [nodeRef(scope)]
      while (another()) {
        p++
        ids.push(nodeRef(scope))
      }
      return ids
    }
    const stmts = (scope: Scope) => {
      while (p < toks.length && !isP('}')) {
        if (eat(';') || eat(',')) continue
        const t = peek()
        if (t.t === 'id' && ['graph', 'node', 'edge'].includes(t.v.toLowerCase()) && isP('[', 1)) {
          p++
          const a = attrList()
          const which = t.v.toLowerCase()
          if (which === 'node') Object.assign(scope.node, a)
          else if (which === 'edge') Object.assign(scope.edge, a)
          else setGraph(scope, a)
          continue
        }
        if (t.t !== 'p' && isP('=', 1)) {
          const k = t.v.toLowerCase()
          p += 2
          const v = toks[p++]
          setGraph(scope, { [k]: v ? (v.t === 'html' ? HTML + v.v : v.v) : '' })
          continue
        }
        // a chain of node lists (`a, b`) / subgraphs joined by edge operators
        const ends: string[][] = []
        for (;;) {
          if (kw('subgraph') || isP('{')) ends.push([...subgraph(scope)])
          else if (peek() && peek().t !== 'p') ends.push(nodeList(scope))
          else throw ends.length ? err(peek(-1), `a node or subgraph expected after “${peek(-1)?.v}”`) : err(peek(), `unexpected “${peek()?.v ?? 'end of text'}”`)
          if (isP('->') || isP('--')) {
            if (isP('->') !== directed) throw err(peek(), `“${peek().v}” in ${directed ? 'a digraph (use “->”)' : 'an undirected graph (use “--”)'}`)
            p++
          } else break
        }
        const a = attrList()
        if (ends.length === 1) {
          for (const id of ends[0]) if (Object.keys(a).length && nodeAttrs.has(id)) Object.assign(nodeAttrs.get(id)!, a)
          continue
        }
        const attrs = { ...scope.edge, ...a }
        for (let k = 0; k + 1 < ends.length; k++) for (const from of ends[k]) for (const to of ends[k + 1]) {
          // `{a b …} -> {c d …}` is an edge from each to each: billions from a short line. (A strict graph keeps one
          // of the edges between two nodes: more are read than are drawn.)
          if (edges.push({ e: { from, to }, attrs }) > 8 * MAX_EDGES) throw tooLarge(nodeAttrs.size, edges.length)
        }
      }
    }
    const setGraph = (scope: Scope, a: Record<string, string>) => {
      if (scope.cluster) Object.assign(clusterAttrs.get(scope.cluster)!, a)
      else if (!scope.name) Object.assign(graphAttrs, a)
      if (a.rank && scope.name !== undefined) (scope as Scope & { rank?: string }).rank = a.rank
    }
    const subgraph = (parent: Scope): Set<string> => {
      let sname: string | undefined
      if (kw('subgraph')) {
        p++
        if (peek() && peek().t !== 'p') sname = toks[p++].v
      }
      const isCluster = !!sname && /^cluster/i.test(sname)
      const scope: Scope & { rank?: string } = { node: { ...parent.node }, edge: { ...parent.edge }, cluster: parent.cluster, members: new Set(), name: sname ?? `__anon${anon++}` }
      if (isCluster) {
        const cid = `${sname}`
        b.cluster(cid, '', parent.cluster)
        clusterAttrs.set(cid, {})
        scope.cluster = cid
      }
      if (eat('{')) {
        const open = toks[p - 1]
        stmts(scope)
        if (!eat('}')) throw err(open, '“{” is never closed (“}” expected)')
      }
      if (scope.rank && /^(same|min|max|source|sink)$/.test(scope.rank) && scope.members.size > 1) same.push([...scope.members])
      for (const m of scope.members) parent.members.add(m)
      return scope.members
    }
    const root: Scope = { node: {}, edge: {}, members: new Set() }
    const open = toks[p - 1]
    stmts(root)
    if (!eat('}')) throw err(open, '“{” is never closed (“}” expected)')

    // attributes → model
    const dir: Dir = ({ LR: 'LR', RL: 'RL', BT: 'BT', TB: 'TB' } as Record<string, Dir>)[(graphAttrs.rankdir ?? 'TB').toUpperCase()] ?? 'TB'
    b.g.dir = dir
    if (graphAttrs.label) b.g.title = plainLabel(graphAttrs.label, named({ G: name }))
    for (const n of b.g.nodes) applyNode(n, nodeAttrs.get(n.id) ?? {}, dir, named({ N: n.id, G: name }))
    for (const c of b.g.clusters) {
      const a = clusterAttrs.get(c.id) ?? {}
      c.label = a.label ? plainLabel(a.label, named({ G: c.id })) : ''
      const st: NodeStyle = {}
      const style = (a.style ?? '').toLowerCase()
      if (style.includes('filled')) st.fill = dotColor(a.fillcolor ?? a.color ?? a.bgcolor) ?? '#d3d3d3'
      else if (a.bgcolor) st.fill = dotColor(a.bgcolor)
      if (a.color || a.pencolor) st.stroke = dotColor(a.pencolor ?? a.color)
      if (style.includes('dashed')) st.dash = '6 4'
      if (style.includes('dotted')) st.dash = '2 3'
      if (a.fontcolor) st.color = dotColor(a.fontcolor)
      if (style.includes('invis')) st.stroke = st.fill = 'none'
      c.style = st
    }
    // strict: at most one edge between two nodes (undirected: in either order); later attributes win
    const seen = new Map<string, { e: GEdge; attrs: Record<string, string> }>()
    const kept: { e: GEdge; attrs: Record<string, string> }[] = []
    for (const x of edges) {
      if (!strict) {
        kept.push(x)
        continue
      }
      const key = directed || x.e.from <= x.e.to ? `${x.e.from}\0${x.e.to}` : `${x.e.to}\0${x.e.from}`
      const old = seen.get(key)
      if (old) Object.assign(old.attrs, x.attrs)
      else {
        // own copy: a chain shares one attribute object between its edges
        const own = { e: x.e, attrs: { ...x.attrs } }
        seen.set(key, own)
        kept.push(own)
      }
    }
    for (const { e, attrs } of kept) b.g.edges.push(applyEdge(e, attrs, directed, named({ G: name, T: e.from, H: e.to, E: `${e.from}${directed ? '->' : '--'}${e.to}` })))
    b.g.sameRank = same
    graphs.push(b.g)
  }
  if (!graphs.length) throw new DiagramError('No “graph” or “digraph” found')
  return graphs
}

function applyNode(n: GNode, a: Record<string, string>, dir: Dir, name: Name) {
  const shapeName = (a.shape ?? 'ellipse').toLowerCase()
  n.shape = SHAPES[shapeName] ?? 'ellipse'
  // (a node without a label shows its name)
  const lab = a.label ?? '\\N'
  const html = lab.startsWith(HTML)
  // (an HTML label without the signs of a record is one text there as well, a table with its rows)
  if ((shapeName === 'record' || shapeName === 'mrecord') && !(html && !/[{|}]/.test(lab))) {
    // (the tags of an HTML label are dropped as the ports of a record are)
    const fields = parseRecord(html ? lab.slice(1).replace(/<br\s*\/?>/gi, '\\n') : lab, name)
    const whole = justified(fields.flatMap(recLines).filter(Boolean).join('\n'))
    n.label = whole.text
    n.align = whole.align
    // TB / BT: the top-level fields sit side by side; LR / RL: they are stacked
    let top = fields
    let across = !(dir === 'LR' || dir === 'RL')
    // a lone `{ }` group around everything just flips the direction
    while (top.length === 1 && Array.isArray(top[0])) {
      top = top[0]
      across = !across
    }
    if (top.length > 1) n.sections = recordSections(top, across)
    // (more than one field: each cell has its own side)
    if (top.length > 1) delete n.align
  } else {
    const text = html ? { text: htmlLabel(lab.slice(1), name) } : justified(escaped(lab, name))
    n.label = text.text
    n.align = text.align
  }
  if (n.shape === 'point') n.label = ''
  if (a.xlabel) n.xlabel = plainLabel(a.xlabel, name)
  const st: NodeStyle = {}
  const style = (a.style ?? '').toLowerCase()
  if (style.includes('filled') || a.fillcolor) st.fill = dotColor(a.fillcolor ?? a.color) ?? '#d3d3d3'
  else if (n.shape !== 'point') st.fill = '#ffffff'
  if (a.color) st.stroke = dotColor(a.color)
  else st.stroke = '#000000'
  if (a.fontcolor) st.color = dotColor(a.fontcolor)
  if (style.includes('dashed')) st.dash = '6 4'
  if (style.includes('dotted')) st.dash = '2 3'
  if (style.includes('bold')) st.sw = 2.4
  if (a.penwidth) st.sw = Math.min(8, Number(a.penwidth) || 1)
  if (style.includes('invis')) st.hidden = true
  if (style.includes('rounded') && n.shape === 'rect') n.shape = 'round'
  if (n.shape === 'none') st.fill = undefined
  n.style = st
}

function applyEdge(e: GEdge, a: Record<string, string>, directed: boolean, name: Name): GEdge {
  const style = (a.style ?? '').toLowerCase()
  const dir = (a.dir ?? (directed ? 'forward' : 'none')).toLowerCase()
  const head = arrow(a.arrowhead, 'arrow')
  const tail = arrow(a.arrowtail, 'arrow')
  e.head = dir === 'forward' || dir === 'both' ? head : 'none'
  e.tail = dir === 'back' || dir === 'both' ? tail : 'none'
  // (both are drawn: the label, and the one Graphviz puts outside)
  const lab = [a.label, a.xlabel].map((v) => (v ? plainLabel(v, name) : '')).filter(Boolean)
  if (lab.length) e.label = lab.join('\n')
  if (a.headlabel) e.headLabel = plainLabel(a.headlabel, name)
  if (a.taillabel) e.tailLabel = plainLabel(a.taillabel, name)
  e.line = style.includes('invis') ? 'hidden' : style.includes('dashed') ? 'dashed' : style.includes('dotted') ? 'dotted' : style.includes('bold') ? 'thick' : 'solid'
  e.color = dotColor(a.color) ?? '#000000'
  if (a.penwidth) e.sw = Math.min(8, Number(a.penwidth) || 1)
  // (minlen=0: the two may share a rank)
  if (a.minlen) e.minlen = Math.max(0, Math.min(6, Number.isFinite(Number(a.minlen)) ? Math.round(Number(a.minlen)) : 1))
  if (/^(false|no|0)$/i.test(a.constraint ?? '')) e.constraint = false
  if (a.weight !== undefined && Number(a.weight) === 0) e.weight = 0
  return e
}

export function renderDot(src: string): Rendered {
  return renderGraph(parseDot(src)[0])
}

export function renderDotAll(src: string): Rendered[] {
  return parseDot(src).map(renderGraph)
}
