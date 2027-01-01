import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { parseDot } from '../src/core/diagram/dot'

const graph = (src: string) => {
  const all = parseDot(src)
  if (all.length !== 1) throw new Error(`expected one graph, got ${all.length}`)
  return all[0]
}
/** what the nodes show, in the order of the text */
const labels = (src: string) => graph(src).nodes.map((n) => n.label)
/** the texts of the picture */
const texts = (src: string) => [...renderDiagrams('graphviz', src)[0].svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1])

describe('Graphviz: a node without a label shows its name', () => {
  // https://graphviz.org/docs/attrs/label/: the default of a node is "\N", and its name is read as any label is
  test('with the line breaks and entities in it', () => {
    expect(labels('digraph { "first\\nsecond" -> "R&amp;D"; "x&lt;y" -> "C:\\\\temp" }')).toEqual(['first\nsecond', 'R&D', 'x<y', 'C:\\temp'])
    expect(texts('digraph { "first\\nsecond" -> "R&amp;D" }')).toEqual(['first', 'second', 'R&amp;D'])
    const [n] = graph('digraph { "left\\lright\\r" }').nodes
    expect([n.label, n.align]).toEqual(['left\nright', ['l', 'r']])
  })

  test('also where a label names it with \\N, as defaults do', () => {
    expect(labels('digraph { node [label="\\N"]; "a\\nb"; "R&amp;D" [label="<\\N>"]; c [label="\\N!"] }')).toEqual(['a\nb', '<R&D>', 'c!'])
    // (in a record it is text, whatever signs it has)
    expect(labels('digraph { node [shape=record]; "a|b"; "{c}" [label="<p> x | { y | \\N }"] }')).toEqual(['a|b', 'x\ny\n{c}'])
  })

  test('an empty label is none', () => {
    expect(labels('digraph { a [label=""]; b }')).toEqual(['', 'b'])
  })
})

describe('Graphviz: a label in quotes is text, one in < > is HTML', () => {
  // https://graphviz.org/doc/info/shapes.html#html
  test('a text that begins with < and ends with > keeps them', () => {
    const g = graph('digraph { label="<top>"; a [label="<init>", xlabel="<x>"]; b [label="<b>x</b>"]; a -> b [label="<clinit>", xlabel="<y>"]; subgraph cluster_c { label="<in>"; c } }')
    expect(g.title).toBe('<top>')
    expect(g.nodes.map((n) => [n.label, n.xlabel])).toEqual([['<init>', '<x>'], ['<b>x</b>', undefined], ['c', undefined]])
    expect(g.edges[0].label).toBe('<clinit>\n<y>')
    expect(g.clusters[0].label).toBe('<in>')
    expect(texts('digraph { a [label="<init>"] }')).toEqual(['&lt;init&gt;'])
  })

  test('the tags of an HTML label are not shown, at the ends of an edge either', () => {
    const g = graph('digraph { label=<<b>top</b>>; a [label=<<b>one</b><br/>two>, xlabel=<<i>x</i>>]; a -> b [label=<<u>l</u>>, headlabel=<<b>h</b>>, taillabel=<<i>t</i><br/>u>] }')
    expect([g.title, g.nodes[0].label, g.nodes[0].xlabel]).toEqual(['top', 'one\ntwo', 'x'])
    expect([g.edges[0].label, g.edges[0].headLabel, g.edges[0].tailLabel]).toEqual(['l', 'h', 't\nu'])
  })

  test('a record with an HTML label keeps its text', () => {
    expect(labels('digraph { node [shape=record]; a [label=<one<br/>two>]; b [label=<<b>x</b> | y>] }')).toEqual(['one\ntwo', 'x\ny'])
    expect(labels('digraph { node [shape=record]; a [label=<<table><tr><td>one</td><td>1</td></tr><tr><td>two</td></tr></table>>]; "x\\ny" [label=<\\N \\n>] }')).toEqual(['one  1\ntwo', 'x\\ny \\n'])
  })

  test('the escapes of an HTML label are the names alone', () => {
    expect(labels('digraph G { "x\\ny" [label=<\\N of \\G>]; b [label=<a\\nb \\\\N>] }')).toEqual(['x\\ny of G', 'a\\nb \\N'])
  })
})

test('Graphviz: \\N, \\G, \\T, \\H and \\E are the names of the things', () => {
  // https://graphviz.org/docs/attr-types/escString/
  const g = graph('digraph G { label="\\G"; a [label="\\N of \\G"]; a -> b [label="\\E", headlabel="\\H", taillabel="\\T"]; subgraph cluster_q { label="\\G!"; c } }')
  expect([g.title, g.nodes[0].label, g.clusters[0].label]).toEqual(['G', 'a of G', 'cluster_q!'])
  expect([g.edges[0].label, g.edges[0].headLabel, g.edges[0].tailLabel]).toEqual(['a->b', 'b', 'a'])
  expect(graph('graph { a -- b [label="\\E"] }').edges[0].label).toBe('a--b')
})

test('Graphviz: entities by name and by number', () => {
  // https://graphviz.org/doc/info/lang.html, "Character encodings": `&amp;`, `&beta;`
  expect(labels('digraph { a [label="&beta;&nbsp;&copy; &#946; &#x3b2; &unknown;"]; b [label=<&beta; &#946; &amp;amp;>]; "&alpha;" }')).toEqual(['β\u00a0© β β &unknown;', 'β β &amp;', 'α'])
  expect(labels('digraph { a [label="&quot;&Ccedil;a&quot; &frac12; &rho;&sigmaf;&sigma;&Omega; &harr; &hearts;&diams; &euro;"] }')).toEqual(['"Ça" ½ ρςσΩ ↔ ♥♦ €'])
})

test('Graphviz: a name put into labels again and again is no way to fill the memory', () => {
  const long = 'x'.repeat(100_000)
  const t = performance.now()
  const draw = (src: string) => void parseDot(src)
  for (const label of [`"${'\\N'.repeat(10_000)}"`, `<${'\\N'.repeat(10_000)}>`]) {
    for (const shape of ['box', 'record']) expect(() => draw(`digraph { node [shape=${shape}]; "${long}" [label=${label}] }`)).toThrow('too long to draw')
    expect(() => draw(`digraph { "${long}" -> b [headlabel=${label.replaceAll('N', 'E')}] }`)).toThrow('too long to draw')
  }
  expect(() => draw(`digraph "${long}" { node [label="\\G"]; ${Array.from({ length: 1000 }, (_, k) => `n${k}`).join(';')} }`)).toThrow('too long to draw')
  // (each node once is no more than the text itself)
  expect(parseDot(`digraph { ${Array.from({ length: 90 }, (_, k) => `"${k}${long}"`).join(';')} }`)[0].nodes.length).toBe(90)
  expect(performance.now() - t).toBeLessThan(5000)
})

test('Graphviz: what strangers write in names and labels stays text', () => {
  const evil = "<script>alert(1)</script><img src=x onerror='alert(1)'>&lt;b&gt;"
  for (const src of [`digraph { "${evil}" }`, `digraph { a [label="${evil}"] }`, `digraph { a [label=<${evil}>] }`, `digraph "${evil}" { label="\\G"; "${evil}" -> b [label="\\E", headlabel="\\H", taillabel=<${evil}>]; c [shape=record, label="${evil}|\\N"] }`]) {
    const { svg } = renderDiagrams('graphviz', src)[0]
    expect(svg).not.toMatch(/<(?:script|img|b)\b/)
    expect(svg).not.toMatch(/&(?!lt;|gt;|quot;|amp;)/)
  }
})
