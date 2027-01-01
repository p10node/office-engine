import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { parseDot } from '../src/core/diagram/dot'
import type { Graph } from '../src/core/diagram/graph'
import { DiagramError, renderDiagrams, sniffDiagram, type DiagramLang } from '../src/core/diagram'
import { layered, type LCluster, type LEdge, type LNode } from '../src/core/diagram/layout'
import { parseDate, parseMermaid } from '../src/core/diagram/mermaid'
import type { Model } from '../src/core/diagram/model'
import { parsePlantUml } from '../src/core/diagram/plantuml'
import { color, textWidth } from '../src/core/diagram/svg'
import { markdownParas, plainFormat } from '../src/core/plain'
import { Engine } from '../src/core/worker/engine'

const enc = (s: string) => new TextEncoder().encode(s)

const graphOf = (m: Model): Graph => {
  if (m.t !== 'graph') throw new Error(`expected a graph, got ${m.t}`)
  return m.graph
}
const edgeList = (g: Graph) => g.edges.map((e) => `${e.from}>${e.to}`)

/** what every picture must be: one self-contained SVG with finite numbers and nothing active */
function checkSvg(svg: string, w: number, h: number) {
  expect(svg.startsWith('<svg xmlns="http://www.w3.org/2000/svg"')).toBe(true)
  expect(svg.endsWith('</svg>')).toBe(true)
  expect(svg).not.toMatch(/NaN|Infinity|undefined/)
  expect(svg).not.toMatch(/<script|<foreignObject|javascript:|url\(|href=|<image|on\w+=/i)
  expect(Number.isFinite(w) && w > 0 && w < 20000).toBe(true)
  expect(Number.isFinite(h) && h > 0 && h < 50000).toBe(true)
  // balanced tags
  const open = (svg.match(/<(svg|text)\b/g) ?? []).length
  const close = (svg.match(/<\/(svg|text)>/g) ?? []).length
  expect(open).toBe(close)
}

const texts = (svg: string) => [...svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1].replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'))

// ---------------------------------------------------------------- samples: every kind draws

const SAMPLES: [string, DiagramLang, string, string[]][] = [
  ['mermaid flowchart', 'mermaid', 'flowchart TD\n  A[Start] -->|go| B{Ok?}\n  B -- yes --> C((Done))\n  B -. no .-> A', ['Start', 'Ok?', 'Done', 'go', 'yes', 'no']],
  ['mermaid sequence', 'mermaid', 'sequenceDiagram\n  autonumber\n  Alice->>+Bob: Hello\n  loop Every minute\n    Bob-->>-Alice: Hi\n  end\n  Note over Alice,Bob: done', ['Alice', 'Bob', 'Hello', 'Hi', 'loop', 'done']],
  ['mermaid class', 'mermaid', 'classDiagram\n  Animal <|-- Duck\n  Animal : +int age\n  class Duck {\n    +swim()\n  }', ['Animal', 'Duck', '+int age', '+swim()']],
  ['mermaid state', 'mermaid', 'stateDiagram-v2\n  [*] --> Still\n  Still --> Moving : push\n  state Moving {\n    [*] --> Slow\n  }\n  Moving --> [*]', ['Still', 'Moving', 'push', 'Slow']],
  ['mermaid er', 'mermaid', 'erDiagram\n  CUSTOMER ||--o{ ORDER : places\n  ORDER {\n    int id PK\n  }', ['CUSTOMER', 'ORDER', 'places', 'id', 'PK']],
  ['mermaid pie', 'mermaid', 'pie title Pets\n  "Dogs" : 386\n  "Cats" : 85', ['Pets', 'Dogs', 'Cats']],
  ['mermaid gantt', 'mermaid', 'gantt\n  title Plan\n  dateFormat YYYY-MM-DD\n  section A\n  Design :a1, 2024-01-01, 10d\n  Build :after a1, 2w', ['Plan', 'Design', 'Build']],
  ['mermaid mindmap', 'mermaid', 'mindmap\n  root((Topic))\n    One\n      Leaf\n    Two', ['Topic', 'One', 'Leaf', 'Two']],
  ['plantuml sequence', 'plantuml', '@startuml\nactor User\nUser -> App ++ : login\nApp --> User -- : ok\n@enduml', ['User', 'App', 'login', 'ok']],
  ['plantuml class', 'plantuml', '@startuml\nclass Car {\n  - speed : int\n  + drive()\n}\ninterface Vehicle\nVehicle <|.. Car\n@enduml', ['Car', 'Vehicle', '- speed : int', '+ drive()']],
  ['plantuml use case', 'plantuml', '@startuml\nactor Customer\nrectangle Shop {\n  (Checkout)\n}\nCustomer --> (Checkout)\n@enduml', ['Customer', 'Shop', 'Checkout']],
  ['plantuml component', 'plantuml', '@startuml\n[Web] --> [API] : HTTPS\ndatabase DB\n[API] --> DB\n@enduml', ['Web', 'API', 'DB', 'HTTPS']],
  ['plantuml state', 'plantuml', '@startuml\n[*] --> Idle\nIdle --> Busy : job\nBusy --> [*]\n@enduml', ['Idle', 'Busy', 'job']],
  ['plantuml activity', 'plantuml', '@startuml\nstart\n:Read;\nif (ok?) then (yes)\n  :Use;\nelse (no)\n  :Fix;\nendif\nstop\n@enduml', ['Read', 'ok?', 'Use', 'Fix', 'yes', 'no']],
  ['plantuml mindmap', 'plantuml', '@startmindmap\n* Root\n** Right\n-- Left\n@endmindmap', ['Root', 'Right', 'Left']],
  ['plantuml wbs', 'plantuml', '@startwbs\n* Project\n** Phase 1\n*** Task\n@endwbs', ['Project', 'Phase 1', 'Task']],
  ['plantuml dot', 'plantuml', '@startdot\ndigraph { a -> b }\n@enddot', ['a', 'b']],
  ['graphviz', 'graphviz', 'digraph G {\n  rankdir=LR\n  subgraph cluster_x { label="Group"; a -> b }\n  b -> c [label="next"]\n  c [shape=box, style=filled, fillcolor=lightblue]\n}', ['Group', 'a', 'b', 'c', 'next']],
]

describe('diagrams draw', () => {
  for (const [name, lang, src, labels] of SAMPLES) {
    test(name, () => {
      const [r] = renderDiagrams(lang, src)
      checkSvg(r.svg, r.w, r.h)
      const shown = texts(r.svg).join('\n')
      for (const l of labels) expect(shown).toContain(l)
    })
  }

  test('several PlantUML diagrams in one file, several DOT graphs', () => {
    expect(renderDiagrams('plantuml', '@startuml\nA -> B\n@enduml\n\n@startuml\nclass X\n@enduml')).toHaveLength(2)
    expect(renderDiagrams('graphviz', 'digraph a { x -> y }\ngraph b { p -- q }')).toHaveLength(2)
  })

  test('unsupported kinds and broken text are DiagramErrors', () => {
    expect(() => renderDiagrams('mermaid', 'gitGraph\n  commit')).toThrow(DiagramError)
    expect(() => renderDiagrams('mermaid', '')).toThrow(DiagramError)
    expect(() => renderDiagrams('plantuml', '@startgantt\n[Task] lasts 5 days\n@endgantt')).toThrow(/not supported/)
    expect(() => renderDiagrams('graphviz', 'not a graph')).toThrow(DiagramError)
    expect(() => renderDiagrams('mermaid', 'sequenceDiagram\n')).toThrow(DiagramError)
  })

  test('text and colors from the source cannot inject markup', () => {
    const [r] = renderDiagrams('mermaid', 'flowchart LR\n  A["<script>alert(1)</script> a < b & c > d"] --> B\n  style A fill:url(javascript:alert(1)),stroke:red" onload="x\n  classDef c fill:#f00,stroke:expression(1)\n  class B c')
    checkSvg(r.svg, r.w, r.h)
    expect(r.svg).not.toContain('<script')
    expect(r.svg).toContain('alert(1) a &lt; b &amp; c &gt; d')
    expect(r.svg).not.toContain('onload')
    const [d] = renderDiagrams('graphviz', 'digraph { a [label="</text><script>x</script>", color="red\\" onclick=\\"x", fillcolor="url(#x)", style=filled] }')
    checkSvg(d.svg, d.w, d.h)
    expect(d.svg).not.toContain('onclick')
  })

  test('colors: hex, rgb(), names; anything else dropped', () => {
    expect(color('#ABC')).toBe('#abc')
    expect(color('#ff000080')).toBe('#ff000080')
    expect(color('rgb(1, 2, 3)')).toBe('rgb(1, 2, 3)')
    expect(color('LightBlue')).toBe('lightblue')
    expect(color('red;x')).toBeUndefined()
    expect(color('url(#a)')).toBeUndefined()
    expect(color('expression(alert(1))')).toBeUndefined()
  })

  test('text widths: wider text, wider boxes; marks take no room', () => {
    expect(textWidth('WWW')).toBeGreaterThan(textWidth('iii'))
    // a tone mark written as a mark of its own adds nothing to the letter's width
    expect(textWidth('Tie\u0302\u0301ng Vie\u0323\u0302t')).toBe(textWidth('Tieng Viet'))
    expect(textWidth('é')).toBe(textWidth('e'))
    expect(textWidth('漢字')).toBe(28)
  })
})

// ---------------------------------------------------------------- what the readers understand

describe('Mermaid', () => {
  test('a node called link, click or callback is a node; the statements of those names are not drawn', () => {
    const g = graphOf(parseMermaid('graph TD\n  link --> next\n  callback --> link\n  click next "https://example.org"\n  link next "https://example.org"\n  accTitle: t\n  callback next fn'))
    expect(edgeList(g)).toEqual(['link>next', 'callback>link'])
  })

  test('flowchart edges: labels, chains, & lists, lengths, kinds', () => {
    const g = graphOf(parseMermaid('graph LR\n  A -- text --> B\n  B -->|pipe| C --> D\n  A & B --> E & F\n  E -.-> F\n  F ==> G\n  G ---> H\n  H --o I\n  I --x J\n  J <--> K\n  K ~~~ L'))
    expect(g.dir).toBe('LR')
    expect(edgeList(g)).toEqual(['A>B', 'B>C', 'C>D', 'A>E', 'A>F', 'B>E', 'B>F', 'E>F', 'F>G', 'G>H', 'H>I', 'I>J', 'J>K', 'K>L'])
    const by = (k: string) => g.edges[edgeList(g).indexOf(k)]
    expect(by('A>B').label).toBe('text')
    expect(by('B>C').label).toBe('pipe')
    expect(by('E>F').line).toBe('dashed')
    expect(by('F>G').line).toBe('thick')
    expect(by('G>H').minlen).toBe(2)
    expect(by('C>D').minlen).toBe(1)
    expect(by('H>I').head).toBe('circle')
    expect(by('I>J').head).toBe('cross')
    expect(by('J>K')).toMatchObject({ head: 'arrow', tail: 'arrow' })
    expect(by('K>L').line).toBe('hidden')
  })

  /** nodes and edges of one line, `A,B | A-"text"point>B`, as mermaid.js 11 and 13 read it */
  const read = (line: string) => {
    const g = graphOf(parseMermaid('graph LR\n' + line))
    return `${g.nodes.map((n) => n.id).join(' ')} | ${g.edges.map((e) => `${e.from} ${e.line === 'solid' ? '' : e.line + ' '}${e.head}${e.label ? ` "${e.label}"` : ''} ${e.to}`).join(', ')}`
  }

  test('the text of a link without spaces (#279)', () => {
    expect(read('A--text-->B')).toBe('A B | A arrow "text" B')
    expect(read('A==text==>B')).toBe('A B | A thick arrow "text" B')
    expect(read('A-.text.->B')).toBe('A B | A dashed arrow "text" B')
    expect(read('A--text---B')).toBe('A B | A none "text" B')
    expect(read('A-.text.-B')).toBe('A B | A dashed none "text" B')
    expect(read('A==text===B')).toBe('A B | A thick none "text" B')
    expect(read('A --two words--> B')).toBe('A B | A arrow "two words" B')
    expect(read('A--"a--b; c"-->B')).toBe('A B | A arrow "a--b; c" B')
    expect(read('A--a-b-->B--v1.2-->C & D')).toBe('A B C D | A arrow "a-b" B, B arrow "v1.2" C, B arrow "v1.2" D')
    expect(read('A<--t-->B--u--x C')).toBe('A B C | A arrow "t" B, B cross "u" C')
    expect(graphOf(parseMermaid('graph LR\nA--t--->B\nB-.t..->C')).edges.map((e) => e.minlen)).toEqual([2, 2])
    // links without a text stay so
    expect(read('A-->B-->C')).toBe('A B C | A arrow B, B arrow C')
    expect(read('A---B-.-C===D')).toBe('A B C D | A none B, B dashed none C, C thick none D')
    expect(read('A--B--C')).toBe('A B C | A none B, B none C')
    expect(read('A--x B--o C')).toBe('A B C | A cross B, B circle C')
  })

  test('a text with spaces ends at an arrow of its own kind (#279)', () => {
    expect(read("A -- state=='done' --> B")).toBe(`A B | A arrow "state=='done'" B`)
    expect(read("A -. k=='v' .-> B")).toBe(`A B | A dashed arrow "k=='v'" B`)
    expect(read('A -- see a.-, b --> B')).toBe('A B | A arrow "see a.-, b" B')
    expect(read('A == a -- b ==> B')).toBe('A B | A thick arrow "a -- b" B')
    expect(read('A == a .-b ==> B -. c --d .-> C')).toBe('A B C | A thick arrow "a .-b" B, B dashed arrow "c --d" C')
    expect(read('A -- x == y --- B == p ==> C')).toBe('A B C | A none "x == y" B, B thick arrow "p" C')
  })

  test('click names any node, a node called click stays one (#279)', () => {
    expect(read('.env --> /src\nclick .env "https://example.org"\nclick /src call open()')).toBe('.env /src | .env arrow /src')
    expect(read('click --> B\nlink ==> C\nclick & B --> D')).toBe('click B link C D | click arrow B, link thick arrow C, click arrow D, B arrow D')
  })

  test('file and package names as node ids (#279)', () => {
    expect(read('main.py --> utils.py')).toBe('main.py utils.py | main.py arrow utils.py')
    expect(read('A-->com.example.Foo-.->./src/a-b.ts')).toBe('A com.example.Foo ./src/a-b.ts | A arrow com.example.Foo, com.example.Foo dashed arrow ./src/a-b.ts')
    expect(read('src/index.ts[Start]--uses-->.env')).toBe('src/index.ts .env | src/index.ts arrow "uses" .env')
    expect(read('A---.env')).toBe('A .env | A none .env')
    expect(read('what? --> a+b & C:\\x & 50%')).toBe('what? a+b C:\\x 50% | what? arrow a+b, what? arrow C:\\x, what? arrow 50%')
    // `&` with spaces is a list, without it is part of a name, as in mermaid.js
    expect(read('A&B --> C & D')).toBe('A&B C D | A&B arrow C, A&B arrow D')
    // the arrow is not part of the name, nor of the class
    expect(read('a-1-->b:::done-->c')).toBe('a-1 b c | a-1 arrow b, b arrow c')
    const g = graphOf(parseMermaid('graph LR\nsubgraph src/core\nb.js\nend\na.js --> b.js\nstyle a.js fill:#fff\nclassDef hot fill:#f00\nclass b.js hot\nclick a.js "https://example.org"'))
    expect(g.nodes.map((n) => [n.id, n.style?.fill, n.cluster])).toEqual([['b.js', '#f00', 'src/core'], ['a.js', '#fff', undefined]])
  })

  test('a line is cut at `;` outside quotes, brackets and pipes only (#279)', () => {
    expect(read('A -->|a; b| B; B -->|"c | d; e"| C')).toBe('A B C | A arrow "a; b" B, B arrow "c | d; e" C')
    expect(read('A[x; y] --> B("p; q"); C')).toBe('A B C | A arrow B')
    expect(() => read('A -->|a; b')).toThrow('line 2')
  })

  test('flowchart nodes: shapes, quoted text, entities, <br>, markdown strings', () => {
    const g = graphOf(parseMermaid('flowchart TD\n  a([stadium]) --> b[(db)]\n  b --> c{{hex}}\n  c --> d[/lean/]\n  d --> e[\\trap/]\n  e --> f>flag]\n  f --> g["quoted (with) [brackets]"]\n  g --> h["A #quot;B#quot;<br/>C"]\n  h --> i["`**bold** text`"]\n  i --> node-1(((double)))'))
    const n = Object.fromEntries(g.nodes.map((x) => [x.id, x]))
    expect(n.a.shape).toBe('stadium')
    expect(n.b.shape).toBe('cylinder')
    expect(n.c.shape).toBe('hexagon')
    expect(n.d.shape).toBe('lean-r')
    expect(n.e.shape).toBe('trap-t')
    expect(n.f.shape).toBe('flag')
    expect(n.g.label).toBe('quoted (with) [brackets]')
    expect(n.h.label).toBe('A "B"\nC')
    expect(n.i.label).toBe('bold text')
    expect(n['node-1'].shape).toBe('doublecircle')
  })

  test('subgraphs, styles and classes', () => {
    const g = graphOf(parseMermaid('flowchart TB\n  x --> a\n  subgraph one [First]\n    a --> b\n    subgraph inner\n      c\n    end\n  end\n  classDef hot fill:#f96,stroke:#333,stroke-width:3px\n  class a hot\n  b:::hot\n  style c fill:red\n  linkStyle 0 stroke:#00f'))
    expect(g.clusters).toEqual([
      { id: 'one', label: 'First', parent: undefined },
      { id: 'inner', label: 'inner', parent: 'one' },
    ])
    const n = Object.fromEntries(g.nodes.map((x) => [x.id, x]))
    expect(n.x.cluster).toBeUndefined()
    expect(n.a.cluster).toBe('one')
    expect(n.c.cluster).toBe('inner')
    expect(n.a.style).toMatchObject({ fill: '#f96', stroke: '#333', sw: 3 })
    expect(n.b.style?.fill).toBe('#f96')
    expect(n.c.style?.fill).toBe('red')
    expect(g.edges[0].color).toBe('#00f')
  })

  test('front matter title, comments and directives', () => {
    const g = graphOf(parseMermaid('---\ntitle: My chart\n---\n%%{init: {"theme": "dark"}}%%\n%% a comment\ngraph TD; A-->B; B-->C'))
    expect(g.title).toBe('My chart')
    expect(edgeList(g)).toEqual(['A>B', 'B>C'])
  })

  test('sequence: messages, activations, notes, blocks', () => {
    const m = parseMermaid('sequenceDiagram\n  participant A as Alice\n  actor B\n  A->>+B: call\n  B-->>-A: back\n  A-)B: async\n  A-xB: lost\n  A<<->>B: both\n  alt yes\n    A->B: a\n  else no\n    A-->B: b\n  end\n  box Aqua Group\n  participant C\n  end\n  Note left of A: n')
    if (m.t !== 'sequence') throw new Error()
    const s = m.seq
    expect(s.participants.map((p) => [p.id, p.label, p.kind])).toEqual([
      ['A', 'Alice', 'participant'],
      ['B', 'B', 'actor'],
      ['C', 'C', 'participant'],
    ])
    const msgs = s.events.filter((e) => e.t === 'msg')
    expect(msgs.map((e) => e.t === 'msg' && [e.text, e.dashed, e.head])).toEqual([
      ['call', false, 'filled'],
      ['back', true, 'filled'],
      ['async', false, 'open'],
      ['lost', false, 'cross'],
      ['both', false, 'filled'],
      ['a', false, 'none'],
      ['b', true, 'none'],
    ])
    expect(msgs[0]).toMatchObject({ activate: true })
    expect(msgs[1]).toMatchObject({ deactivate: true })
    expect(s.events.map((e) => e.t).filter((t) => t !== 'msg')).toEqual(['block', 'else', 'end', 'note'])
  })

  test('class diagram: members, generics, relations with cardinality', () => {
    const g = graphOf(parseMermaid('classDiagram\n  class Shape~T~ {\n    <<interface>>\n    +area() double\n    +name String\n  }\n  Shape <|-- Circle\n  Circle "1" *-- "many" Point : has\n  Circle ..> Util'))
    const shape = g.nodes.find((n) => n.id === 'Shape')!
    expect(shape.sections!.map((s) => s.rows.map((r) => r.join(' ')))).toEqual([['«interface»', 'Shape<T>'], ['+name String'], ['+area() double']])
    expect(g.edges.map((e) => [e.from, e.to, e.tail, e.head, e.line, e.label, e.tailLabel, e.headLabel])).toEqual([
      ['Shape', 'Circle', 'triangle', 'none', 'solid', undefined, undefined, undefined],
      ['Circle', 'Point', 'diamond', 'none', 'solid', 'has', '1', 'many'],
      ['Circle', 'Util', 'none', 'open', 'dashed', undefined, undefined, undefined],
    ])
  })

  test('ER cardinalities', () => {
    const g = graphOf(parseMermaid('erDiagram\n  A ||--o{ B : x\n  B }|..|{ C : "y z"\n  C |o--o| D : w\n  D one or more to zero or many E : v'))
    expect(g.edges.map((e) => [e.tail, e.head, e.line, e.label])).toEqual([
      ['one', 'zero-many', 'solid', 'x'],
      ['one-many', 'one-many', 'dashed', 'y z'],
      ['zero-one', 'zero-one', 'solid', 'w'],
      ['one-many', 'zero-many', 'solid', 'v'],
    ])
  })

  test('gantt dates: formats, durations, dependencies', () => {
    expect(parseDate('2024-03-05', 'YYYY-MM-DD')).toBe(Date.UTC(2024, 2, 5))
    expect(parseDate('05/03/24 14:30', 'DD/MM/YY HH:mm')).toBe(Date.UTC(2024, 2, 5, 14, 30))
    expect(parseDate('1700000000', 'X')).toBe(1700000000000)
    const m = parseMermaid('gantt\n  dateFormat YYYY-MM-DD\n  section S\n  A :a, 2024-01-01, 3d\n  B :b, after a, 1w\n  C :crit, 2024-01-20, 2024-01-25\n  M :milestone, m, after b, 0d')
    if (m.t !== 'gantt') throw new Error()
    const day = 864e5
    expect(m.gantt.sections[0].tasks.map((t) => [(t.start - Date.UTC(2024, 0, 1)) / day, (t.end - t.start) / day, !!t.crit, !!t.milestone])).toEqual([
      [0, 3, false, false],
      [3, 7, false, false],
      [19, 5, true, false],
      [10, 0, false, true],
    ])
  })
})

describe('PlantUML', () => {
  test('blocks, comments, skinparams and titles', () => {
    const [m] = parsePlantUml("@startuml\n' comment\n/' block\ncomment '/\nskinparam monochrome true\nskinparam sequence {\n  ArrowColor red\n}\ntitle Hello\nA -> B : hi\n@enduml")
    if (m.t !== 'sequence') throw new Error(m.t)
    expect(m.seq.title).toBe('Hello')
    expect(m.seq.participants.map((p) => p.id)).toEqual(['A', 'B'])
  })

  test('sequence arrows and return', () => {
    const [m] = parsePlantUml('@startuml\nparticipant "Long Name" as L\nA -> L ++ : call\nL --> A : dashed\nA ->> L : thin\nA <- L : left\nA -> L : x\nreturn done\nA ->x L : lost\n== Part ==\n...\n|||\n@enduml')
    if (m.t !== 'sequence') throw new Error(m.t)
    expect(m.seq.participants.map((p) => [p.id, p.label])).toEqual([
      ['L', 'Long Name'],
      ['A', 'A'],
    ])
    const msgs = m.seq.events.flatMap((e) => (e.t === 'msg' ? [[e.from, e.to, e.text, e.dashed, e.head]] : []))
    expect(msgs).toEqual([
      ['A', 'L', 'call', false, 'filled'],
      ['L', 'A', 'dashed', true, 'filled'],
      ['A', 'L', 'thin', false, 'open'],
      ['L', 'A', 'left', false, 'filled'],
      ['A', 'L', 'x', false, 'filled'],
      ['L', 'A', 'done', true, 'filled'],
      ['A', 'L', 'lost', false, 'cross'],
    ])
    expect(m.seq.events.map((e) => e.t).filter((t) => t !== 'msg')).toEqual(['divider', 'delay', 'space'])
  })

  test('class diagram: bodies, relations, packages', () => {
    const g = graphOf(parsePlantUml('@startuml\npackage shop {\n  abstract class Item {\n    - price : int\n    + total() : int\n  }\n  enum Kind {\n    A\n    B\n  }\n}\nItem <|-- Book\nItem "1" o-- "*" Kind : has >\nBook ..> Kind\n@enduml')[0])
    expect(g.clusters.map((c) => c.id)).toEqual(['shop'])
    const item = g.nodes.find((n) => n.id === 'Item')!
    expect(item.cluster).toBe('shop')
    expect(item.sections!.map((s) => s.rows.map((r) => r[0]))).toEqual([['«abstract»', 'Item'], ['- price : int', '+ total() : int']])
    expect(g.edges.map((e) => [e.from, e.to, e.tail, e.head, e.line, e.label, e.tailLabel, e.headLabel])).toEqual([
      ['Item', 'Book', 'triangle', 'none', 'solid', undefined, undefined, undefined],
      ['Item', 'Kind', 'odiamond', 'none', 'solid', 'has', '1', '*'],
      ['Book', 'Kind', 'none', 'arrow', 'dashed', undefined, undefined, undefined],
    ])
  })

  test('activity: branches, loops and forks are joined up', () => {
    const g = graphOf(parsePlantUml('@startuml\nstart\n:a;\nif (c?) then (y)\n  :b;\nelseif (d?) then (z)\n  :e;\nelse (n)\n  :f;\nendif\nwhile (more?)\n  :g;\nendwhile\nrepeat\n  :h;\nrepeat while (again?) is (yes)\nfork\n  :i;\nfork again\n  :j;\nend fork\nstop\n@enduml')[0])
    const label = (id: string) => g.nodes.find((n) => n.id === id)!.label || g.nodes.find((n) => n.id === id)!.shape
    const pairs = g.edges.map((e) => `${label(e.from)}>${label(e.to)}${e.label ? `(${e.label})` : ''}`)
    for (const p of ['start>a', 'a>c?', 'c?>b(y)', 'c?>d?', 'd?>e(z)', 'd?>f(n)', 'b>more?', 'e>more?', 'f>more?', 'more?>g', 'g>more?', 'h>again?', 'i>bar', 'j>bar', 'bar>end']) expect(pairs).toContain(p)
  })

  test('an actor can link directly to a shorthand use case, component or actor', () => {
    for (const [target, name, shape] of [['(Start)', 'Start', 'ellipse'], ['[Web app]', 'Web app', 'component'], [':Guest:', 'Guest', 'actor']]) {
      const g = graphOf(parsePlantUml(`@startuml\nactor User\nUser -> ${target}\n@enduml`)[0])
      expect(g.nodes.map((n) => [n.id, n.shape])).toEqual([['User', 'actor'], [name, shape]])
      expect(g.edges[0]).toMatchObject({ from: 'User', to: name, head: 'arrow' })
      const reverse = graphOf(parsePlantUml(`@startuml\nactor User\n${target} <- User\n@enduml`)[0])
      expect(reverse.edges[0]).toMatchObject({ from: name, to: 'User', tail: 'arrow' })
    }
    const g = graphOf(parsePlantUml('@startuml\nactor User\nUser --> (Start) : begins\n@enduml')[0])
    expect(g.edges[0]).toMatchObject({ from: 'User', to: 'Start', label: 'begins', head: 'arrow' })
  })

  test('shorthand in the text of a message does not change a sequence into a graph', () => {
    const [m] = parsePlantUml('@startuml\nactor User\nUser -> App : call (x)\nApp --> User : reply [ok] -> (next)\n@enduml')
    if (m.t !== 'sequence') throw new Error(m.t)
    expect(m.seq.events.flatMap((e) => e.t === 'msg' ? [e.text] : [])).toEqual(['call (x)', 'reply [ok] -> (next)'])
  })

  test('use case and component elements', () => {
    const g = graphOf(parsePlantUml('@startuml\nactor :Shopper: as S\nusecase "Pay now" as UC\nS --> UC\n[Front end] -up-> [API]\nnode "Box" as N\ncloud Net\nN --> Net\n@enduml')[0])
    const n = Object.fromEntries(g.nodes.map((x) => [x.id, x]))
    expect(n.S).toMatchObject({ shape: 'actor', label: 'Shopper' })
    expect(n.UC).toMatchObject({ shape: 'ellipse', label: 'Pay now' })
    expect(n['Front end'].shape).toBe('component')
    expect(n.N.shape).toBe('box3d')
    expect(n.Net.shape).toBe('cloud')
    // "up": laid out from API to Front end, the arrow still at API
    expect(g.edges[1]).toMatchObject({ from: 'API', to: 'Front end', tail: 'arrow', head: 'none' })
  })
})

describe('Graphviz', () => {
  test('a string that ends with an escaped backslash ends at its quote', () => {
    // (the quote after `\\` was read as escaped: "unterminated string")
    const [g] = parseDot(String.raw`digraph { a [label="C:\\"]; b [label="say \"hi\""]; a -> b }`)
    expect(g.nodes.map((n) => n.label)).toEqual(['C:\\', 'say "hi"'])
    expect(edgeList(g)).toEqual(['a>b'])
  })

  test('defaults, chains, subgraph ends, clusters, rank=same, attributes', () => {
    const [g] = parseDot(`
      # preprocessor line
      strict digraph "G" {
        graph [rankdir=LR, label="Title"]
        node [shape=box color=blue]
        edge [style=dashed]
        a -> b -> c [label="x"];
        {d e} -> f
        subgraph cluster_one { label = "One"; style=filled; fillcolor="#eeeeee"; g; h }
        { rank = same; b; f }
        a:port1 -> g:n [dir=back, arrowtail=odiamond, color="0.000 1.000 1.000"]
        i [label="{A|<p>B|C}", shape=record]
        j [label=<<b>bold</b><br/>two>, shape=plaintext]
        k [label="\\N line\\lnext"]
        /* comment */ l [style=invis] // trailing
      }`)
    expect(g.dir).toBe('LR')
    expect(g.title).toBe('Title')
    expect(edgeList(g)).toEqual(['a>b', 'b>c', 'd>f', 'e>f', 'a>g'])
    expect(g.edges[0]).toMatchObject({ label: 'x', line: 'dashed', head: 'arrow', tail: 'none' })
    expect(g.edges[4]).toMatchObject({ head: 'none', tail: 'odiamond', color: '#ff0000' })
    const n = Object.fromEntries(g.nodes.map((x) => [x.id, x]))
    expect(n.a).toMatchObject({ shape: 'rect', style: { stroke: 'blue' } })
    expect(n.g.cluster).toBe('cluster_one')
    expect(g.clusters[0]).toMatchObject({ label: 'One', style: { fill: '#eeeeee' } })
    expect(g.sameRank).toEqual([['b', 'f']])
    // rankdir=LR stacks the top-level fields, so the braces turn them into a row
    expect(n.i.sections!.map((s) => s.rows)).toEqual([[['A', 'B', 'C']]])
    expect(n.j.label).toBe('bold\ntwo')
    expect(n.k.label).toBe('k line\nnext')
    expect(n.l.style?.hidden).toBe(true)
  })

  test('undirected graphs have no arrowheads; gray levels and hex colors', () => {
    const [g] = parseDot('graph { a -- b [color=gray50]; b -- c [color="#00ff00"] }')
    expect(g.edges.map((e) => [e.head, e.tail, e.color])).toEqual([
      ['none', 'none', '#808080'],
      ['none', 'none', '#00ff00'],
    ])
  })
})

// ---------------------------------------------------------------- the layout keeps things apart

function rng(seed: number) {
  return () => {
    seed = (seed * 1103515245 + 12345) & 0x7fffffff
    return seed / 0x7fffffff
  }
}

describe('layered layout', () => {
  test('random graphs with clusters: nodes never overlap, cluster boxes hold their nodes and no others', () => {
    for (let run = 0; run < 40; run++) {
      const r = rng(run + 1)
      const nc = Math.floor(r() * 4)
      const clusters: LCluster[] = []
      for (let c = 0; c < nc; c++) clusters.push({ parent: c > 0 && r() < 0.3 ? Math.floor(r() * c) : -1, pad: [10, 10, 24, 10], minW: 40 })
      const N = 3 + Math.floor(r() * 18)
      const nodes: LNode[] = Array.from({ length: N }, () => ({ w: 30 + r() * 90, h: 20 + r() * 40, cluster: nc && r() < 0.6 ? Math.floor(r() * nc) : -1 }))
      const edges: LEdge[] = []
      const E = Math.floor(N * (0.8 + r()))
      for (let k = 0; k < E; k++) edges.push({ v: Math.floor(r() * N), w: Math.floor(r() * N), minlen: 1 + (r() < 0.2 ? 1 : 0), weight: 1, label: r() < 0.2 ? { w: 40, h: 16 } : undefined })
      const out = layered(nodes, edges, clusters, { nodesep: 30, ranksep: 40, edgesep: 10 })
      const box = (k: number) => ({ x0: out.nodes[k].x - nodes[k].w / 2, x1: out.nodes[k].x + nodes[k].w / 2, y0: out.nodes[k].y - nodes[k].h / 2, y1: out.nodes[k].y + nodes[k].h / 2 })
      const overlap = (a: ReturnType<typeof box>, b: ReturnType<typeof box>) => a.x0 < b.x1 - 0.5 && b.x0 < a.x1 - 0.5 && a.y0 < b.y1 - 0.5 && b.y0 < a.y1 - 0.5
      for (let a = 0; a < N; a++) {
        expect(Number.isFinite(out.nodes[a].x) && Number.isFinite(out.nodes[a].y)).toBe(true)
        for (let b = a + 1; b < N; b++) expect(overlap(box(a), box(b))).toBe(false)
      }
      const inside = (k: number, c: number) => {
        for (let x = nodes[k].cluster; x >= 0; x = clusters[x].parent) if (x === c) return true
        return false
      }
      clusters.forEach((_, c) => {
        const cb = out.clusters[c]
        if (!cb) return
        const b = { x0: cb.x, x1: cb.x + cb.w, y0: cb.y, y1: cb.y + cb.h }
        for (let k = 0; k < N; k++) {
          const nb = box(k)
          if (inside(k, c)) expect(nb.x0 >= b.x0 - 0.5 && nb.x1 <= b.x1 + 0.5 && nb.y0 >= b.y0 - 0.5 && nb.y1 <= b.y1 + 0.5).toBe(true)
          else expect(overlap(nb, b)).toBe(false)
        }
      })
      for (const e of out.edges) {
        if (!e) continue
        for (const s of e.segs) for (const p of s.p) expect(Number.isFinite(p.x) && Number.isFinite(p.y)).toBe(true)
      }
    }
  })

  test('edges point down the ranks; a cycle is kept, one edge drawn backwards', () => {
    const nodes: LNode[] = [0, 1, 2].map(() => ({ w: 40, h: 20, cluster: -1 }))
    const out = layered(nodes, [{ v: 0, w: 1, minlen: 1, weight: 1 }, { v: 1, w: 2, minlen: 1, weight: 1 }, { v: 2, w: 0, minlen: 1, weight: 1 }], [], { nodesep: 20, ranksep: 30, edgesep: 10 })
    expect(out.nodes[0].y).toBeLessThan(out.nodes[1].y)
    expect(out.nodes[1].y).toBeLessThan(out.nodes[2].y)
    // the back edge starts at node 2 (bottom) and ends at node 0
    const back = out.edges[2]!
    expect(back.start.y).toBeGreaterThan(out.nodes[0].y)
    const end = back.segs[back.segs.length - 1].p.at(-1)!
    expect(end.y).toBeLessThan(out.nodes[1].y)
  })

  test('an edge through dummies is one smooth curve: no piece swings out past its ends, the pieces meet without a corner', () => {
    // a labelled graph doubles every edge length, so each edge passes a dummy halfway: the bend spreads over the
    // whole edge instead of sitting in the short piece after the dummy
    const nodes: LNode[] = [{ w: 60, h: 24, cluster: -1 }, { w: 80, h: 24, cluster: -1 }, { w: 90, h: 60, cluster: -1 }, { w: 50, h: 24, cluster: -1 }]
    const edges: LEdge[] = [
      { v: 0, w: 1, minlen: 2, weight: 1 },
      { v: 1, w: 2, minlen: 2, weight: 1 },
      { v: 2, w: 0, minlen: 2, weight: 1, label: { w: 20, h: 14 } },
      { v: 2, w: 3, minlen: 2, weight: 1, label: { w: 24, h: 14 } },
    ]
    const out = layered(nodes, edges, [], { nodesep: 20, ranksep: 30, edgesep: 10 })
    const dir = (p: { x: number; y: number }, q: { x: number; y: number }) => Math.atan2(q.y - p.y, q.x - p.x)
    let curved = 0
    let joins = 0
    for (const e of out.edges) {
      if (!e) continue
      let from = e.start
      e.segs.forEach((s, k) => {
        const to = s.p[s.p.length - 1]
        if (s.c === 'C') {
          curved++
          for (const c of [s.p[0], s.p[1]]) {
            expect(c.x).toBeGreaterThanOrEqual(Math.min(from.x, to.x) - 1e-6)
            expect(c.x).toBeLessThanOrEqual(Math.max(from.x, to.x) + 1e-6)
            expect(c.y).toBeGreaterThanOrEqual(Math.min(from.y, to.y) - 1e-6)
            expect(c.y).toBeLessThanOrEqual(Math.max(from.y, to.y) + 1e-6)
          }
          const next = e.segs[k + 1]
          if (next?.c === 'C') {
            joins++
            expect(Math.abs(dir(s.p[1], to) - dir(to, next.p[0]))).toBeLessThan(1e-6)
          }
        }
        from = to
      })
    }
    expect(curved).toBeGreaterThan(0)
    expect(joins).toBeGreaterThan(0)
  })

  test('an arrow on a short last piece does not fold the curve back', () => {
    const [r] = renderDiagrams('mermaid', 'flowchart LR\n  A[Process] --> B[Export CSV]\n  B --> C{Done?}\n  C -->|no| A\n  C -->|yes| D[Finish]')
    const paths = [...r.svg.matchAll(/<path d="([^"]+)"/g)].map((m) => m[1])
    expect(paths.length).toBe(4)
    for (const d of paths) {
      const nums = d.match(/-?[\d.]+/g)!.map(Number)
      let p = { x: nums[0], y: nums[1] }
      for (const m of d.matchAll(/([LC])([^LC]+)/g)) {
        const v = m[2].trim().split(/\s+/).map(Number)
        const to = { x: v[v.length - 2], y: v[v.length - 1] }
        if (m[1] === 'C') {
          // the legs of the control polygon never turn against each other (a trimmed end point behind the first
          // control point did that)
          const legs = [{ x: v[0] - p.x, y: v[1] - p.y }, { x: v[2] - v[0], y: v[3] - v[1] }, { x: to.x - v[2], y: to.y - v[3] }]
          expect(legs[0].x * legs[1].x + legs[0].y * legs[1].y).toBeGreaterThanOrEqual(-1e-6)
          expect(legs[1].x * legs[2].x + legs[1].y * legs[2].y).toBeGreaterThanOrEqual(-1e-6)
        }
        p = to
      }
    }
  })
})

// ---------------------------------------------------------------- opening files

async function open(src: Blob | Uint8Array, name?: string) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(src, name ? { name } : {})
  await engine.call('docx.start', [])
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const paras = blocks.filter((b): b is Paragraph => b.t === 'p')
  return { engine, info, paras }
}
const imgs = (ps: Paragraph[]) => ps.flatMap((p) => p.runs.filter((r) => r.t === 'img'))
const textOf = (ps: Paragraph[]) => ps.map((p) => p.runs.map((r) => (r.t === 'text' ? r.text : '')).join(''))

describe('diagram files open as documents', () => {
  test('format from the extension, the MIME type or the content', () => {
    const head = (s: string) => enc(s)
    expect(plainFormat('a.mmd', undefined, head('graph TD\nA-->B'), true)).toBe('mermaid')
    expect(plainFormat('a.mermaid', undefined, head('x'), true)).toBe('mermaid')
    expect(plainFormat('a.puml', undefined, head('@startuml'), true)).toBe('plantuml')
    expect(plainFormat('a.gv', undefined, head('digraph {}'), true)).toBe('graphviz')
    expect(plainFormat('a.dot', undefined, head('digraph {}'), true)).toBe('graphviz')
    // a Word 97 template (.dot) is an OLE file, not a graph
    expect(plainFormat('a.dot', undefined, new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), false)).toBeNull()
    expect(plainFormat(undefined, 'text/plain', head('sequenceDiagram\n A->>B: x'), true)).toBe('mermaid')
    expect(plainFormat(undefined, undefined, head('@startuml\nA -> B\n@enduml'), true)).toBe('plantuml')
    expect(plainFormat(undefined, undefined, head('digraph G {\n a -> b\n}'), true)).toBe('graphviz')
    expect(plainFormat(undefined, 'text/vnd.graphviz', head('graph { a -- b }'), true)).toBe('graphviz')
    // still text / CSV / Markdown
    expect(plainFormat(undefined, 'text/plain', head('graph theory notes'), true)).toBe('text')
    expect(plainFormat('notes.txt', undefined, head('graph TD\nA-->B'), true)).toBe('text')
    expect(sniffDiagram('# Heading\n\ngraph TD')).toBeNull()
    expect(sniffDiagram('pie is my favourite dessert')).toBeNull()
    expect(sniffDiagram('timeline of the project:\n- start')).toBeNull()
    expect(sniffDiagram('graph theory notes {\n}')).toBeNull()
    expect(sniffDiagram('pie showData title Pets\n "a": 1')).toBe('mermaid')
    expect(sniffDiagram('graph LR; A-->B')).toBe('mermaid')
    expect(sniffDiagram('strict digraph "my graph" {\n}')).toBe('graphviz')
    expect(sniffDiagram('graph G\n{\n a -- b\n}')).toBe('graphviz')
    expect(sniffDiagram('graph TD\n  A --> B')).toBe('mermaid')
    expect(sniffDiagram('%% comment\nflowchart LR\n A-->B')).toBe('mermaid')
    expect(sniffDiagram('/* c */\ndigraph {\n}')).toBe('graphviz')
  })

  test('a .mmd file: one picture, an SVG part, saved and reopened as Word', async () => {
    const { info, paras, engine } = await open(enc('flowchart LR\n  A[Hello] --> B[World]'), 'hello.mmd')
    expect(info).toMatchObject({ kind: 'docx', imported: 'mermaid', name: 'hello.mmd' })
    const [img] = imgs(paras)
    expect(img).toBeDefined()
    const part = (await engine.call('part', [(img as { target: string }).target])) as Blob
    expect(part.type).toBe('image/svg+xml')
    const svg = await part.text()
    expect(svg).toContain('>Hello</text>')
    const saved = (await engine.call('save', [])) as Blob
    const again = await open(saved)
    expect(again.info.imported).toBeUndefined()
    expect(imgs(again.paras)).toHaveLength(1)
  })

  test('wide drawings get a landscape page; big ones are scaled to fit', async () => {
    const chain = Array.from({ length: 14 }, (_, k) => `n${k} --> n${k + 1}`).join('\n')
    const { paras, engine } = await open(enc(`graph LR\n${chain}`), 'wide.mmd')
    const [img] = imgs(paras) as { w: number; h: number }[]
    // landscape text area: 9" = 648 pt
    expect(img.w).toBeLessThanOrEqual(648.5)
    const saved = (await engine.call('save', [])) as Blob
    const { ZipArchive } = await import('../src/core/zip')
    const { BlobSource } = await import('../src/core/source')
    const zip = await ZipArchive.open(new BlobSource(saved))
    expect(await zip.text('word/document.xml')).toContain('w:orient="landscape"')
  })

  test('a diagram that cannot be drawn: why, then its source', async () => {
    const { paras } = await open(enc('journey\n  title My day\n  section Go\n    Walk: 5: Me'), 'day.mmd')
    expect(imgs(paras)).toHaveLength(0)
    const t = textOf(paras)
    expect(t[0]).toBe('Mermaid diagram not drawn: Mermaid “journey” diagrams are not supported yet')
    expect(t[1]).toContain('title My day')
  })

  test('Markdown: diagram code blocks drawn, other code blocks kept as code', async () => {
    const md = '# Doc\n\nBefore\n\n```mermaid\ngraph TD\n  A --> B\n```\n\n```plantuml\n@startuml\nA -> B : hi\n@enduml\n```\n\n~~~dot\ndigraph { x -> y }\n~~~\n\n```js\nconst graph = 1\n```\n\nAfter'
    const { paras, info } = await open(enc(md), 'doc.md')
    expect(info.imported).toBe('markdown')
    expect(imgs(paras)).toHaveLength(3)
    const t = textOf(paras).filter(Boolean)
    expect(t).toEqual(['Doc', 'Before', 'const graph = 1', 'After'])
  })

  test('HTML: mermaid / plantuml / dot blocks of a web page drawn', async () => {
    const html =
      '<h1>Page</h1><p>Intro</p><pre class="mermaid">graph TD\n  A --&gt; B</pre>' +
      '<div class="diagram mermaid">sequenceDiagram\n  A-&gt;&gt;B: hi</div>' +
      '<pre><code class="language-dot">digraph { x -&gt; y }</code></pre>' +
      '<pre><code class="language-js">let a = 1</code></pre><p>End</p>'
    const { paras, info } = await open(enc(html), 'page.html')
    expect(info.imported).toBe('html')
    expect(imgs(paras)).toHaveLength(3)
    expect(textOf(paras).filter(Boolean)).toEqual(['Page', 'Intro', 'let a = 1', 'End'])
  })
})

describe('Graphviz forms drawn as Graphviz draws them (#282)', () => {
  const dot = (body: string) => parseDot(`digraph { ${body} }`)[0]
  const drawn = (body: string) => renderDiagrams('graphviz', `digraph { ${body} }`)[0]
  /** where the text `t` is drawn, and how it is anchored */
  const place = (svg: string, t: string) => {
    const m = new RegExp(`<text x="([\\d.]+)" y="([\\d.]+)"([^>]*)>${t.replace(/[+()|]/g, '\\$&')}</text>`).exec(svg)
    if (!m) throw new Error(`not drawn: ${t}`)
    return { x: Number(m[1]), y: Number(m[2]), anchor: /text-anchor="(\w+)"/.exec(m[3])?.[1] ?? 'start' }
  }

  test('record labels: \\l and \\r put their line to a side, and a break at the end of a field adds no line', () => {
    const g = dot('node [shape=record]; U [label="{User|+ id : int\\l+ name : str\\l|+ save()\\l}"]')
    const [n] = g.nodes
    expect(n.sections!.map((s) => s.rows)).toEqual([[['User']], [['+ id : int'], ['+ name : str']], [['+ save()']]])
    const { svg } = drawn('node [shape=record]; U [label="{User|+ id : int\\l+ name : str\\l|+ save()\\l|r\\r}"]')
    expect(place(svg, '+ id : int')).toMatchObject({ anchor: 'start', x: place(svg, '+ name : str').x })
    expect(place(svg, '+ save()').x).toBe(place(svg, '+ id : int').x)
    expect(place(svg, 'User').anchor).toBe('middle')
    expect(place(svg, 'r').anchor).toBe('end')
    // side by side, too
    const two = drawn('node [shape=record]; a [label="one\\r|a longer line\\lb\\l"]').svg
    expect(place(two, 'one').anchor).toBe('end')
    expect(place(two, 'b').x).toBe(place(two, 'a longer line').x)
  })

  test('a plain label keeps the side of each line; edge labels stay centered', () => {
    const { svg } = drawn('a [shape=box, label="a long first line that is not wrapped at all, however long it is\\ltwo\\rthree"]; a -> b [label="x\\ly\\l"]')
    expect(place(svg, 'two').anchor).toBe('end')
    expect(place(svg, 'three').anchor).toBe('middle')
    expect(place(svg, 'a long first line that is not wrapped at all, however long it is').anchor).toBe('start')
    expect(svg).not.toMatch(/[\u0001\u0002]/)
    expect(dot('a -> b [label="x\\ly\\l"]').edges[0].label).toBe('x\ny')
    expect(dot('a [label="C:\\\\lib"]').nodes[0].label).toBe('C:\\lib')
  })

  test('constraint=false ranks nothing; weight=0 and minlen=0', () => {
    const rankOf = (body: string) => {
      const { svg } = drawn(body)
      return (t: string) => place(svg, t).y
    }
    let y = rankOf('a->b; a->c; b->c [constraint=false]')
    expect(y('b')).toBe(y('c'))
    // against the ranks, and in a cycle with it
    y = rankOf('a->b->c; c->a [constraint=false]')
    expect(y('a')).toBeLessThan(y('b'))
    expect(y('b')).toBeLessThan(y('c'))
    y = rankOf('c->a [constraint=false]; a->b->c')
    expect(y('a')).toBeLessThan(y('c'))
    y = rankOf('a->b [minlen=0]; a->c')
    expect(y('a')).toBe(y('b'))
    expect(dot('a->b [weight=0]').edges[0].weight).toBe(0)
    const head = drawn('a->b; a->c; c->b [constraint=false]').svg
    expect(head.match(/<polygon /g)).toHaveLength(3)
  })

  test('node lists on either side of an edge, and in a node statement', () => {
    expect(edgeList(dot('a->b,c'))).toEqual(['a>b', 'a>c'])
    expect(edgeList(dot('a, b -> c'))).toEqual(['a>c', 'b>c'])
    // ports, quoted names; a subgraph is one end of its own
    expect(edgeList(dot('a:p, "b c":q:n -> d -> {e f}'))).toEqual(['a>d', 'b c>d', 'd>e', 'd>f'])
    expect(edgeList(dot('{a b} -> c, d'))).toEqual(['a>c', 'a>d', 'b>c', 'b>d'])
    expect(edgeList(dot('a -> b,\r\n\tc; d'))).toEqual(['a>b', 'a>c'])
    const g = dot('a, b [shape=box]; c, rankdir=LR')
    expect(g.nodes.map((n) => [n.id, n.shape])).toEqual([['a', 'rect'], ['b', 'rect'], ['c', 'ellipse']])
    expect(g.dir).toBe('LR')
  })

  test('a node’s xlabel is drawn beside it, and is text', () => {
    for (const dir of ['TB', 'LR']) {
      const r = drawn(`rankdir=${dir}; c [xlabel="hi <b> & there, a long way past the node"]; c -> d; c -> c`)
      checkSvg(r.svg, r.w, r.h)
      expect(texts(r.svg)).toContain('hi <b> & there, a long way past the node')
      const at = place(r.svg, 'hi &lt;b&gt; &amp; there, a long way past the node')
      const wide = textWidth('hi <b> & there, a long way past the node', 13)
      expect(at.anchor === 'start' ? at.x + wide : at.x + wide / 2).toBeLessThanOrEqual(r.w)
      expect(at.y).toBeLessThan(r.h)
    }
  })

  test('numbered X11 shades', () => {
    const fill = (c: string) => dot(`a [fillcolor="${c}"]`).nodes[0].style!.fill
    expect([fill('steelblue4'), fill('palegreen3'), fill('LightBlue2'), fill('/x11/red1'), fill('steelblue'), fill('gray50')]).toEqual(['#36648b', '#7ccd7c', '#b2dfee', '#ff0000', 'steelblue', '#808080'])
  })
})

describe('Mermaid: every line is read, left out on purpose, or an error (#280)', () => {
  const graph = (src: string) => graphOf(parseMermaid(src))
  const classes = (body: string) => graph(`classDiagram\n${body}`)
  const node = (g: Graph, id: string) => g.nodes.find((n) => n.id === id)!
  const rows = (g: Graph, id: string) => node(g, id).sections!.flatMap((s) => s.rows.map((r) => r.join(' ')))
  const seq = (body: string) => {
    const m = parseMermaid(`sequenceDiagram\n${body}`)
    if (m.t !== 'sequence') throw new Error(m.t)
    return m.seq
  }
  const messages = (body: string) => seq(body).events.flatMap((e) => (e.t === 'msg' ? [`${e.from}>${e.to}: ${e.text}`] : []))
  const er = (body: string) => graph(`erDiagram\n${body}`)
  const state = (body: string) => graph(`stateDiagram-v2\n${body}`)
  const gantt = (body: string) => {
    const m = parseMermaid(`gantt\ndateFormat YYYY-MM-DD\n${body}`)
    if (m.t !== 'gantt') throw new Error(m.t)
    return m.gantt
  }
  const day = (at: number) => new Date(at).toISOString().slice(0, 10)

  test('class: names in backticks, nested generics, a body or an annotation on the line', () => {
    const g = classes('class `My Class`\n`My Class` --> B')
    expect(g.nodes.map((n) => n.id)).toEqual(['My Class', 'B'])
    expect(edgeList(g)).toEqual(['My Class>B'])
    expect(rows(classes('class A {\n  +Map~String, List~int~~ items\n  +List~List~T~~ grid\n  ~hidden\n}'), 'A')).toEqual(['A', '+Map<String, List<int>> items', '+List<List<T>> grid', '~hidden', ...[]])
    expect(rows(classes('class Duck { +quack() }\nDuck : +swim()'), 'Duck')).toEqual(['Duck', '+quack()', '+swim()'])
    expect(rows(classes('class Zed <<abstract>> {\n  +run()\n}'), 'Zed')).toEqual(['«abstract»', 'Zed', '+run()'])
    expect(classes('class Empty {}\nclass B:::styled\nclass C["A label"]').nodes.map((n) => n.id)).toEqual(['Empty', 'B', 'C'])
    expect(classes('namespace N["Shown"] {\n  class A\n}').clusters.map((c) => c.label)).toEqual(['Shown'])
  })

  test('ER: quoted names, no space around the relation, either cardinality on either side', () => {
    expect(edgeList(er('"Order Item" ||--|| X : has'))).toEqual(['Order Item>X'])
    expect(edgeList(er('CUSTOMER||--o{ORDER : places'))).toEqual(['CUSTOMER>ORDER'])
    expect(edgeList(er('LINE-ITEM }o..o{ Überweisung : "a b"'))).toEqual(['LINE-ITEM>Überweisung'])
    expect(er('PERSON o{--|| HOUSE:::big : has').edges[0]).toMatchObject({ from: 'PERSON', to: 'HOUSE', tail: 'zero-many', head: 'one' })
    expect(edgeList(er('A one or more to zero or more B : x\nA many(1) optionally to 1 C : y'))).toEqual(['A>B', 'A>C'])
    expect(rows(er('p[Person] { string name PK, FK "who" }'), 'p')).toEqual(['Person', 'string name PK, FK who'])
    const g = er('subgraph one [The first]\n  A\nend\nA ||--|| B : x')
    expect(g.clusters.map((c) => c.label)).toEqual(['The first'])
    expect(g.nodes.map((n) => n.id)).toEqual(['A', 'B'])
  })

  test('sequence: a name that begins with a keyword is a name; autonumber counts as it is told', () => {
    expect(messages('link->>API: resolve\ndetails-service->>DB: q\nopt-api->>DB: q\npar-svc->>B: x')).toEqual(['link>API: resolve', 'details-service>DB: q', 'opt-api>DB: q', 'par-svc>B: x'])
    expect(seq('opt-api->>DB: q').events.map((e) => e.t)).toEqual(['msg'])
    expect(messages('A ->> + B : wrap:hi: there;\nB-->>-A: #59;')).toEqual(['A>B: hi: there', 'B>A: ;'])
    expect(seq('link Alice: Dashboard @ https://example.org\nlinks Bob: {"a":"b"}\nA->>B: x').participants.map((p) => p.id)).toEqual(['A', 'B'])
    const nums = (body: string) => seq(body).events.flatMap((e) => (e.t === 'msg' ? [e.num] : []))
    expect(nums('autonumber 10 5\nA->>B: x\nB->>A: y')).toEqual(['10', '15'])
    expect(nums('A->>B: x\nautonumber\nA->>B: x\nautonumber off\nA->>B: x')).toEqual([undefined, '1', undefined])
    expect(texts(renderDiagrams('mermaid', 'sequenceDiagram\nautonumber 10 5\nA->>B: x\nB->>A: y')[0].svg)).toEqual(expect.arrayContaining(['10', '15']))
  })

  test('state: a class on a state, regions of a composite state, its description', () => {
    const g = state('classDef still fill:#ff0000\n[*] --> Still:::still\nStill --> Moving: go: now')
    expect(g.nodes.map((n) => n.label)).not.toContain('::still')
    expect(node(g, 'Still').style?.fill).toBe('#ff0000')
    expect(g.edges[1].label).toBe('go: now')
    const r = state('state Active {\n  [*] --> A\n  --\n  [*] --> B\n}')
    const [active, ...regions] = r.clusters
    expect(active.id).toBe('Active')
    expect(regions.map((c) => c.parent)).toEqual(['Active', 'Active'])
    expect(node(r, 'A').cluster).toBe(regions[0].id)
    expect(node(r, 'B').cluster).toBe(regions[1].id)
    // one start in each region
    expect(r.nodes.filter((n) => n.shape === 'start')).toHaveLength(2)
    const { svg, w, h } = renderDiagrams('mermaid', 'stateDiagram-v2\nstate Active {\n  A\n  --\n  B\n}')[0]
    checkSvg(svg, w, h)
    expect(state('N: Another Composite\nstate N {\n  A\n}').clusters[0].label).toBe('Another Composite')
    expect(state('accTitle: t\naccDescr {\n  two\n  lines\n}\nhide empty description\nA').nodes.map((n) => n.id)).toEqual(['A'])
  })

  test('Gantt: excluded days are stepped over, and a plan of a few days has days on its axis', () => {
    const [task, next] = gantt('excludes weekends\nTask : t, 2024-01-05, 3d\nNext : after t, 1d').sections[0].tasks
    expect([day(task.start), day(task.end), day(next.start)]).toEqual(['2024-01-05', '2024-01-10', '2024-01-10'])
    const sat = gantt('excludes monday, 2024-01-03\nweekend friday\nTask : 2024-01-01, 2d').sections[0].tasks[0]
    expect(day(sat.end)).toBe('2024-01-04')
    // as mermaid: the bar of a day before a weekend stops there, what comes after it starts on Monday
    const [fri, mon] = gantt('excludes weekends\nTask : t, 2024-01-05, 1d\nNext : after t, 1d').sections[0].tasks
    expect([day(fri.shown!), day(fri.end), day(mon.start)]).toEqual(['2024-01-06', '2024-01-08', '2024-01-08'])
    // an end that is a date in another form than YYYY-MM-DD is counted too
    expect(day(gantt('dateFormat DD/MM/YYYY\nexcludes weekends\nTask : 05/01/2024, 08/01/2024').sections[0].tasks[0].end)).toBe('2024-01-10')
    // an end that is a date stands
    expect(day(gantt('excludes weekends\nTask : 2024-01-05, 2024-01-07').sections[0].tasks[0].end)).toBe('2024-01-07')
    expect(() => gantt('excludes monday tuesday wednesday thursday friday saturday sunday\nTask : 2024-01-01, 2d')).toThrow(DiagramError)
    const axis = (body: string) => texts(renderDiagrams('mermaid', `gantt\ndateFormat YYYY-MM-DD\n${body}`)[0].svg).filter((t) => /\d\d:\d\d|\d{4}-/.test(t))
    expect(axis('Task : 2024-01-05, 3d')).toEqual(['2024-01-05', '2024-01-06', '2024-01-07', '2024-01-08'])
    expect(axis('Task : 2024-01-05, 12h')[0]).toBe('2024-01-05')
    expect(texts(renderDiagrams('mermaid', 'gantt\ndateFormat HH:mm\nTask : 09:00, 3h')[0].svg)).toContain('10:00')
  })

  test('a line that is not read is named under the drawing with its number and text, in every kind', () => {
    for (const [header, kind, drawable] of [
      ['sequenceDiagram', 'sequence diagram', 'A->>B: x'],
      ['classDiagram', 'class diagram', 'A --> B'],
      ['stateDiagram-v2', 'state diagram', 'A --> B'],
      ['erDiagram', 'ER diagram', 'A ||--o{ B : x'],
      ['pie', 'pie chart', '"a" : 1'],
      ['gantt', 'Gantt chart', 't : 1d'],
    ]) {
      const [img] = renderDiagrams('mermaid', `${header}\n%% note\n  what is this ??\n${drawable}`)
      expect(img.note).toBe('Not drawn: line 3 “what is this ??”')
      expect(img.svg).toContain('<desc>Not drawn: line 3 “what is this ??”</desc>')
      expect(img.svg).toContain('>Not drawn: line 3 “what is this ??”</text>')
      // with nothing else to draw, it is the error
      expect(() => renderDiagrams('mermaid', `${header}\n%% note\n  what is this ??`)).toThrow(`Mermaid ${kind}, line 3: cannot read “what is this ??”`)
      // and what describes the diagram is none
      expect(renderDiagrams('mermaid', `${header}\naccTitle: a\naccDescr: b\n${drawable}`)[0].note).toBeUndefined()
    }
  })

  test('a link with thousands of spaces and no end is read at once', () => {
    for (const begin of ['--', '==', '-.']) {
      const t = performance.now()
      try {
        parseMermaid(`graph TD\nA ${begin}${' '.repeat(3900)}x`)
      } catch (e) {
        expect(e).toBeInstanceOf(DiagramError)
      }
      expect(performance.now() - t).toBeLessThan(2000)
    }
    expect(graph('graph TD\nA --   a  b   --> B\nB -- --> C').edges.map((e) => e.label ?? '')).toEqual(['a  b', ''])
  })
})

describe('PlantUML: the forms of #281, and no line dropped', () => {
  const model = (body: string) => parsePlantUml(`@startuml\n${body}\n@enduml`)[0]
  const graph = (body: string) => graphOf(model(body))
  const seq = (body: string) => {
    const m = model(body)
    if (m.t !== 'sequence') throw new Error(m.t)
    return m.seq
  }
  const nums = (body: string) => seq(body).events.flatMap((e) => (e.t === 'msg' ? [e.num] : []))
  const draw = (body: string) => {
    const [{ svg, w, h }] = renderDiagrams('plantuml', `@startuml\n${body}\n@enduml`)
    checkSvg(svg, w, h)
    return svg
  }
  const node = (g: Graph, id: string) => g.nodes.find((n) => n.id === id)!
  const labels = (g: Graph) => g.edges.map((e) => e.label ?? '')

  test('entities with attributes or crow’s feet make an ER diagram', () => {
    const g = graph('entity User {\n  * id : number\n  --\n  name\n}\nentity Order {\n}\nUser ||--o{ Order')
    expect(g.nodes.map((n) => n.id)).toEqual(['User', 'Order'])
    expect(g.edges[0]).toMatchObject({ from: 'User', to: 'Order', tail: 'one', head: 'zero-many' })
    expect(edgeList(graph('entity A\nentity B\nA }o..|| B'))).toEqual(['A>B'])
    // an entity that only takes part in messages is a participant still
    expect(seq('entity A\nactor B\nB -> A : x || y').participants.map((p) => p.kind)).toEqual(['entity', 'actor'])
  })

  test('extends and implements are the arrows they stand for', () => {
    const g = graph('class H extends I implements J, K {\n}')
    expect(g.edges.map((e) => `${e.from} ${e.line} ${e.tail} ${e.to}`)).toEqual(['I solid triangle H', 'J dashed triangle H', 'K dashed triangle H'])
    expect(node(g, 'J').sections![0].rows[0]).toEqual(['«interface»'])
    expect(graph('class "A extends B"\nclass Foo<? extends Element>\nFoo --> X').edges).toHaveLength(1)
  })

  test('Class::member ends link the classes and name the members', () => {
    const g = graph('class A {\n  x\n}\nclass B {\n  y\n}\nA::x --> B::y : uses')
    expect(g.edges[0]).toMatchObject({ from: 'A', to: 'B', tailLabel: 'x', headLabel: 'y', label: 'uses' })
    const names = graph('set separator ::\nclass X1::X2::foo\nX1::X2::foo --> Y')
    expect(names.nodes.map((n) => n.label)).toEqual(['X1::X2::foo', 'Y'])
    expect(names.edges).toHaveLength(1)
  })

  test('if (…) is / equals (…) names the branch', () => {
    for (const word of ['is', 'equals']) {
      const g = graph(`start\nif (a?) ${word} (yes) then\n:x;\nelseif (b) ${word} (ok) then\n:y;\nendif`)
      expect(g.nodes.filter((n) => n.shape === 'diamond').map((n) => n.label)).toEqual(['a?', 'b'])
      expect(labels(g)).toEqual(expect.arrayContaining(['yes', 'ok']))
    }
  })

  test('autonumber: start, step, format, stop, resume, levels', () => {
    expect(nums('autonumber 10 10\nA -> B\nB -> A')).toEqual(['10', '20'])
    expect(nums('autonumber\nA -> B\nautonumber stop\nA -> B\nautonumber resume\nA -> B')).toEqual(['1', undefined, '2'])
    expect(nums('autonumber "<b>[000]"\nA -> B\nautonumber 15 "<b>(<u>##</u>)"\nA -> B\nautonumber 40 10 "<font color=red>Message 0"\nA -> B')).toEqual(['[001]', '(15)', 'Message 40'])
    expect(nums('autonumber 1.1.1\nA -> B\nautonumber inc A\nA -> B')).toEqual(['1.1.1', '2.1.1'])
  })

  test('groups take the colour of their ground', () => {
    const s = seq('A -> B\nalt#Gold #LightBlue success\nB -> A\nelse #Pink failure\nB -> A\nend')
    expect(s.events.filter((e) => e.t === 'block' || e.t === 'else')).toEqual([
      { t: 'block', kind: 'alt', label: 'success', fill: 'lightblue' },
      { t: 'else', label: 'failure', fill: 'pink' },
    ])
    const svg = draw('A -> B\nalt #LightBlue success\nB -> A\nend')
    expect(svg).toContain('fill="lightblue"')
    expect(texts(svg)).toContain('[success]')
  })

  test('forms that used to be dropped are read', () => {
    expect(edgeList(graph('[*] --> Closed\nClosed <-- Opened : close\nstate H <<history*>>'))).toEqual(['__start>Closed', 'Opened>Closed'])
    expect(node(graph('[*] --> A\nA --> [H]'), '[H]').label).toBe('H')
    expect(node(graph('component c [\ntwo\nlines\n]'), 'c').label).toBe('two\nlines')
    expect(node(graph('folder f {\n}'), 'f').shape).toBe('folder')
    expect(labels(graph('class A\nA --> B : go\nnote on link: why'))).toEqual(['go\nwhy'])
    expect(edgeList(graph('cloud a\ncloud b\na -(0)- b'))).toEqual(['a>b'])
    expect(edgeList(graph(':User: --> (Use)\nfoo --> bar #green;line.dashed : #x'))).toEqual(['User>Use', 'foo>bar'])
    expect(seq('participant A\nalice -> bob --++ #gold: hi\ncreate Other\n& bob -> Other').participants.map((p) => p.id)).toEqual(['A', 'alice', 'bob', 'Other'])
    const [tree] = parsePlantUml('@startmindmap\n* r\n** a\nleft side\n** b\n@endmindmap')
    expect(tree.t === 'tree' && tree.root.children.map((c) => c.side)).toEqual(['right', 'left'])
  })

  test('what only tunes the look or writes around the diagram is left out', () => {
    const g = graph('skinparam class {\n  BackgroundColor red\n}\n<style>\nclassDiagram {\n}\n</style>\nhide <<x>> circle\nremove *\nheader\n  text\nendheader\nclass A\nA --> B')
    expect(edgeList(g)).toEqual(['A>B'])
    // lost and found messages have an end outside the picture
    expect(seq('A -> B\n[-> A: in\nB ->] : out\n?o-> B').events).toHaveLength(1)
    expect(seq('A -> B : is it ->?').events).toHaveLength(1)
  })

  test('a line that is not read is named under the drawing with its number in the file, in every kind', () => {
    const note = (src: string) => renderDiagrams('plantuml', src)[0].note
    const of = (body: string) => note(`@startuml\n${body}\n@enduml`)
    expect(of("' note\nA -> B : x\nwhat is this ??")).toBe('Not drawn: line 4 “what is this ??”')
    expect(of('!define X y\nclass A\nwhat is this ??')).toBe('Not drawn: line 4 “what is this ??”')
    expect(of('[*] --> A\nwhat is this ??')).toBe('Not drawn: line 3 “what is this ??”')
    expect(of('start\n:a;\nwhat is this ??')).toBe('Not drawn: line 4 “what is this ??”')
    expect(note('text\n@startmindmap\n* r\nwhat\n@endmindmap')).toBe('Not drawn: line 4 “what”')
  })

  test('with nothing else to draw, a line that is not read is the error', () => {
    for (const [body, message] of [
      ['A -> B : x', ''],
      ['class A {\n}\n', ''],
    ])
      expect(renderDiagrams('plantuml', `@startuml\n${body}${message}\n@enduml`)[0].note).toBeUndefined()
    expect(() => renderDiagrams('plantuml', '@startuml\nwhat is this ??\n@enduml')).toThrow('PlantUML diagram, line 2: cannot read “what is this ??”')
    expect(() => renderDiagrams('plantuml', '@startmindmap\nwhat\n@endmindmap')).toThrow('PlantUML mind map, line 2: cannot read “what”')
  })

  test('the text of a source is text in the picture', () => {
    const svg = draw('class "<script>x</script>" as A\nA::"<img onerror=1>" --> B\nB [q"<i] --> C')
    expect(svg).not.toMatch(/<script|<img/)
    expect(draw('A -> B\nalt #url(x) a<b\nB -> A\nend')).not.toContain('url(')
  })
})

describe('the note under a diagram that lacks lines', () => {
  const draw = (body: string) => renderDiagrams('mermaid', `sequenceDiagram\nA->>B: x\n${body}`)[0]

  test('names three lines in their order and counts the rest, each cut at 60 characters', () => {
    const img = draw(`??1\n??2\n??${'é'.repeat(80)}\n??4\n??5`)
    expect(img.note).toBe(`Not drawn: line 3 “??1”; Not drawn: line 4 “??2”; Not drawn: line 5 “??${'é'.repeat(58)}…”; and 2 more`)
    checkSvg(img.svg, img.w, img.h)
  })

  test('is part of the size of the picture and is text in it', () => {
    const plain = draw('')
    const img = draw('?? <img onerror=1> url(#x) & more words that make the line wider than the drawing')
    expect(img.h).toBeGreaterThan(plain.h)
    expect(img.w).toBeGreaterThan(plain.w)
    expect(img.svg).toContain(`width="${img.w}" height="${img.h}" viewBox="0 0 ${img.w} ${img.h}"><rect x="0" y="0" width="${img.w}" height="${img.h}" fill="#ffffff"/>`)
    expect(img.svg).toContain('&lt;img onerror=1&gt;')
    expect(img.svg).not.toContain('<img')
  })

  test('says what closes nothing and what is never closed', () => {
    expect(draw('end').note).toBe('Not drawn: line 3 “end”')
    expect(draw('loop x\nA->>B: y').note).toBe('Never closed: line 3 “loop x”')
    const of = (lang: DiagramLang, src: string) => renderDiagrams(lang, src)[0].note
    expect(of('mermaid', 'classDiagram\nclass A {\n+x')).toBe('Never closed: line 2 “class A {”')
    expect(of('mermaid', 'classDiagram\nclass A\n}')).toBe('Not drawn: line 3 “}”')
    expect(of('mermaid', 'stateDiagram-v2\nstate S {\nA --> B')).toBe('Never closed: line 2 “state S {”')
    expect(of('mermaid', 'stateDiagram-v2\nA --> B\nnote right of A\nlost')).toBe('Never closed: line 3 “note right of A”')
    expect(of('mermaid', 'erDiagram\nA {\nint id')).toBe('Never closed: line 2 “A {”')
    expect(of('plantuml', '@startuml\nA -> B : x\nnote over A\nlost\n@enduml')).toBe('Never closed: line 3 “note over A”')
    expect(of('plantuml', '@startuml\nA -> B : x\nend\n@enduml')).toBe('Not drawn: line 3 “end”')
    expect(of('plantuml', '@startuml\nclass A\n}\n@enduml')).toBe('Not drawn: line 3 “}”')
    expect(of('plantuml', '@startuml\n[*] --> A\n}\n@enduml')).toBe('Not drawn: line 3 “}”')
    expect(of('plantuml', '@startuml\nstart\n:a;\n}\n@enduml')).toBe('Not drawn: line 4 “}”')
  })

  test('stands in the words of the picture, in an imported file too', () => {
    const paras = markdownParas('```mermaid\nsequenceDiagram\nA->>B: x\n??\n```\n')
    expect(JSON.stringify(paras)).toContain('Mermaid diagram. Not drawn: line 3 “??”')
  })
})

describe('Mermaid Gantt: the lines that are no tasks', () => {
  const tasks = (body: string) => {
    const m = parseMermaid(`gantt\ndateFormat YYYY-MM-DD\n${body}\nTask :a1, 2024-01-01, 2d`)
    if (m.t !== 'gantt') throw new Error(m.t)
    return m.gantt.sections.flatMap((s) => s.tasks.map((t) => t.name))
  }

  test('a directive is none, whatever colons it holds', () => {
    for (const line of [
      'todayMarker stroke-width:5px,stroke:#0f0,opacity:0.5',
      'todayMarker off',
      'axisFormat %H:%M',
      'tickInterval 1week',
      'weekday monday',
      'topAxis',
      'click a1 href "https://example.com/a:b"',
      'click a1 call done("a:b")',
    ])
      expect([line, tasks(line)]).toEqual([line, ['Task']])
  })

  test('a task whose name begins like one is a task', () => {
    for (const name of ['vert', 'click through', 'topAxis work', 'weekday cover']) expect(tasks(`${name} : 2024-01-01, 1d`)).toEqual([name, 'Task'])
  })
})

describe('PlantUML sequence: how a frame ends', () => {
  const events = (body: string) => {
    const m = parsePlantUml(`@startuml\n${body}\n@enduml`)[0]
    if (m.t !== 'sequence') throw new Error(m.t)
    return { types: m.seq.events.map((e) => e.t), note: renderDiagrams('plantuml', `@startuml\n${body}\n@enduml`)[0].note }
  }

  test('`end` with a comment ends it, as `also` and `par2` are read', () => {
    for (const end of ['end alt', 'end loop', 'end group', 'end the first try', 'end // done'])
      expect(events(`group g\nA -> B : x\n${end}`)).toEqual({ types: ['block', 'msg', 'end'], note: undefined })
    expect(events('par2 p\nA -> B : x\nalso q\nA -> B : y\nend par')).toEqual({ types: ['block', 'msg', 'else', 'msg', 'end'], note: undefined })
  })

  test('a participant called `end` still sends, and `end box` ends no frame', () => {
    expect(events('participant end\nend -> A : x')).toEqual({ types: ['msg'], note: undefined })
    expect(events('box b\nparticipant A\nend box\nA -> A : x')).toEqual({ types: ['msg'], note: undefined })
  })
})

describe('PlantUML activity: words that end with a `;`', () => {
  test('are read as without it', () => {
    const body = (s: string) => `start${s}\nfork${s}\n:a;\nfork again${s}\n:b;\ndetach${s}\nend fork${s}\nif (x?) then\n:c;\nkill${s}\nendif${s}\nsplit${s}\n:d;\nsplit again${s}\nend${s}\nend split${s}\nstop${s}`
    const [without, ended] = [body(''), body(';')].map((b) => renderDiagrams('plantuml', `@startuml\n${b}\n@enduml`)[0])
    expect(ended.note).toBeUndefined()
    expect(ended.svg).toBe(without.svg)
    expect(renderDiagrams('plantuml', '@startuml\nstart;\nstop;\n@enduml')[0].note).toBeUndefined()
    const loops = (end: string) => renderDiagrams('plantuml', `@startuml\nstart\nwhile (x?) is (yes)${end}\n:a;\nendwhile (no)${end}\nrepeat${end}\n:b;\nrepeat while (y?)${end}\nif (z?) then (yes)${end}\n:c;\nelse (no)${end}\n:d;\nendif${end}\nstop\n@enduml`)[0]
    expect(loops(';')).toEqual(loops(''))
    expect(renderDiagrams('plantuml', '@startuml\nA -> B\n|||\nA <- B\n@enduml')[0].note).toBeUndefined()
  })
})

describe('PlantUML: what any diagram may hold and draws nothing', () => {
  const draw = (body: string) => renderDiagrams('plantuml', `@startuml\n${body}\n@enduml`)[0]

  test('skins, sizes, paper and addresses change nothing, in every kind', () => {
    const lines = ['skin rose', 'skinparamlocked monochrome true', 'minwidth 300', 'rotate', 'footbox', 'url of A is [[https://example.com]]', 'url for A [[https://example.com{tip}]]', 'url "B" [[x]]']
    for (const body of ['A -> B : x', 'class A\nA --> B', '[*] --> A', 'start\n:a;\nstop']) {
      const plain = draw(body)
      const img = draw(`${lines.join('\n')}\n${body}`)
      expect([body, img.note]).toEqual([body, undefined])
      expect(img.svg).toBe(plain.svg)
    }
  })

  test('the address at an element or a link is taken off, and what it stands at is drawn', () => {
    for (const [written, plain] of [
      ['A -> B [[http://example.com]] : hello', 'A -> B : hello'],
      ['participant A [[http://example.com{tip}]]\nA -> A : x', 'participant A\nA -> A : x'],
      ['class A [[http://example.com]]\nA --> B', 'class A\nA --> B'],
      ['A --> B [[http://example.com]]', 'A --> B'],
      ['state S [[http://example.com]]\n[*] --> S', 'state S\n[*] --> S'],
    ]) {
      expect([written, draw(written).note]).toEqual([written, undefined])
      expect(draw(written).svg).toBe(draw(plain).svg)
    }
    expect(draw('A -> B : see [[http://example.com here]]').svg).toContain('[[http://example.com here]]')
  })
})

describe('Mermaid ER: keys of an attribute', () => {
  test('need no space after their comma', () => {
    for (const keys of ['PK,FK', 'PK, FK', 'PK ,FK']) {
      const img = renderDiagrams('mermaid', `erDiagram\nBOOK {\n  string isbn ${keys} "c"\n}`)[0]
      expect([keys, img.note]).toEqual([keys, undefined])
      expect(img.svg).toContain('>PK, FK</text>')
    }
  })
})

describe('forms that were not read', () => {
  const draw = (lang: DiagramLang, src: string) => {
    const img = renderDiagrams(lang, src)[0]
    return { note: img.note, texts: [...img.svg.matchAll(/>([^<>]+)<\/text>/g)].map((m) => m[1]) }
  }

  test('a class body parted by `== sep ==` is a class diagram', () => {
    const got = draw('plantuml', '@startuml\nclass A {\n  == sep ==\n  x\n  ...\n}\nclass B\nA --> B\n@enduml')
    expect(got.note).toBeUndefined()
    expect(got.texts).toContain('x')
  })

  test('`state A : text`, and a pie label in single quotes', () => {
    expect(draw('mermaid', 'stateDiagram-v2\nstate A : desc\nA --> B')).toEqual({ note: undefined, texts: expect.arrayContaining(['A', 'desc', 'B']) })
    expect(draw('mermaid', "pie\n'a' : 1\n\"b\" : 1")).toEqual({ note: undefined, texts: expect.arrayContaining(['a', 'b']) })
  })

  test('a message with a half head and a ring, and a name that ends like a ring', () => {
    expect(draw('plantuml', '@startuml\nparticipant A\nA o\\\\-- B : y\n@enduml')).toEqual({ note: undefined, texts: expect.arrayContaining(['A', 'B', 'y']) })
    const names = draw('plantuml', '@startuml\nparticipant Hugo\nHugo->B : y\n@enduml').texts
    expect(names).toContain('Hugo')
    expect(names).not.toContain('Hug')
  })
})

describe('Mermaid keywords in any case', () => {
  const same = (written: string, plain: string) => {
    const [a, b] = [written, plain].map((s) => renderDiagrams('mermaid', s)[0])
    expect([written, a.note]).toEqual([written, undefined])
    expect(a.svg).toBe(b.svg)
  }

  test('are read as Mermaid reads them, and names that look like one stay names', () => {
    same('sequenceDiagram\nParticipant C\nLoop x\nA->>C: q\nEnd\nNote over A: n', 'sequenceDiagram\nparticipant C\nloop x\nA->>C: q\nend\nnote over A: n')
    same('stateDiagram-v2\nState S {\nDirection LR\nA --> B\n}', 'stateDiagram-v2\nstate S {\ndirection LR\nA --> B\n}')
    same('erDiagram\nSubgraph g\nA ||--o{ B : x\nEnd', 'erDiagram\nsubgraph g\nA ||--o{ B : x\nend')
    same('gantt\nDateFormat YYYY-MM-DD\nSection S\nt : 2024-01-01, 1d', 'gantt\ndateFormat YYYY-MM-DD\nsection S\nt : 2024-01-01, 1d')
    expect(renderDiagrams('mermaid', 'sequenceDiagram\nAlt->>End: x')[0].svg).toContain('>End</text>')
    expect(renderDiagrams('mermaid', 'erDiagram\nEnd')[0].svg).toContain('>End</text>')
  })
})

describe('a group with nothing in it', () => {
  const names = (lang: DiagramLang, src: string) => [...renderDiagrams(lang, src)[0].svg.matchAll(/>([^<>]+)<\/text>/g)].map((m) => m[1])

  test('a composite state with nothing in it is drawn as a state, and linked', () => {
    expect(names('plantuml', '@startuml\nstate Dashed #red|green ##[dashed]blue {\n}\nstate E {\n}\nE --> A\n@enduml').sort()).toEqual(['A', 'Dashed', 'E'])
    expect(renderDiagrams('plantuml', '@startuml\nstate Dashed #red|green {\n}\n@enduml')[0].svg).toContain('fill="red"')
    expect(names('mermaid', 'stateDiagram-v2\nstate E {\n}\nE --> A').sort()).toEqual(['A', 'E'])
  })

  test('empty containers stand where they were declared', () => {
    const g = graphOf(parsePlantUml('@startuml\nnode a {\n}\ncloud b {\n}\nframe c\nfolder d {\n}\n@enduml')[0])
    expect(g.nodes.map((n) => n.id)).toEqual(['a', 'b', 'c', 'd'])
  })
})

describe('an opener that is never closed takes nothing with it', () => {
  const note = (lang: DiagramLang, src: string) => renderDiagrams(lang, src)[0].note
  const uml = (body: string) => note('plantuml', `@startuml\n${body}\n@enduml`)
  const texts = (lang: DiagramLang, src: string) => [...renderDiagrams(lang, src)[0].svg.matchAll(/>([^<>]+)<\/text>/g)].map((m) => m[1])

  test('it is named, and the lines after it are read', () => {
    for (const opener of ['<style>', 'sprite $x {', 'title', 'header', 'footer', 'legend right', 'skinparam sequence {', "/' open"]) {
      const src = `@startuml\nA -> B : one\n${opener}\nA -> B : two\nA -> B : three\n@enduml`
      expect([opener, note('plantuml', src)]).toEqual([opener, `Never closed: line 3 “${opener}”`])
      expect(texts('plantuml', src)).toEqual(expect.arrayContaining(['one', 'two', 'three']))
    }
    for (const opener of ['!if 0', '!ifdef NOPE']) {
      const src = `@startuml\nA -> B : one\n${opener}\nA -> B : two\n!else\nA -> B : three\n@enduml`
      expect(note('plantuml', src)).toBe(`Never closed: line 3 “${opener}” (what follows it is read)`)
      expect(texts('plantuml', src)).toEqual(expect.arrayContaining(['one', 'two', 'three']))
    }
    for (const [header, a, b] of [['stateDiagram-v2', 'A --> B', 'B --> C'], ['sequenceDiagram', 'A->>B: x', 'B->>C: y'], ['flowchart LR', 'A --> B', 'B --> C']]) {
      const src = `${header}\n${a}\naccDescr {\n${b}`
      expect(note('mermaid', src)).toBe('Never closed: line 3 “accDescr {”')
      expect(texts('mermaid', src)).toContain('C')
    }
  })

  test('what is closed is left out as before, and an opener after a block that is closed is read', () => {
    expect(uml('skinparam a {\nskinparam b {\n}\nA -> B : one')).toBe('Never closed: line 2 “skinparam a {”')
    for (const body of ['<style>\nq\n</style>', 'legend\nq\nend legend', "/'\nq\n'/", '!if 0\nq\n!endif', 'skinparam a {\nskinparam b {\n}\n}'])
      expect([body, uml(`${body}\nA -> B : one`)]).toEqual([body, undefined])
  })

  test('tens of thousands of them are read in time', () => {
    for (const opener of ['<style>', 'skinparam a {', 'title', 'legend', '!if 0']) {
      const t = performance.now()
      try {
        renderDiagrams('plantuml', `@startuml\n${`${opener}\n`.repeat(30_000)}A -> B : one\n@enduml`)
      } catch (e) {
        expect(e).toBeInstanceOf(DiagramError)
      }
      expect(performance.now() - t).toBeLessThan(3000)
    }
  })
})

describe('PlantUML activity: a block never closed, a label nothing carries', () => {
  const note = (lang: DiagramLang, src: string) => renderDiagrams(lang, src)[0].note
  const uml = (body: string) => note('plantuml', `@startuml\n${body}\n@enduml`)

  test('each is named', () => {
    for (const opener of ['if (a?) then', 'while (a?)', 'fork', 'split', 'repeat', 'switch (a?)', 'partition p {', 'group g'])
      expect([opener, uml(`start\n${opener}\n${opener.startsWith('switch') ? 'case (x)\n' : ''}:x;`)]).toEqual([opener, `Never closed: line 3 “${opener}”`])
    expect(uml('start\n:a;\n-> lost;')).toBe('Not drawn: line 4 “-> lost;”')
    expect(uml('start\n:a;\n-> lost;\n-> kept;\n:b;\nstop')).toBe('Not drawn: line 4 “-> lost;”')
    expect(uml('start\n:a;\nif (q?) then (y)\n:b;\nendif\n-> kept;\n:c;\nstop')).toBeUndefined()
  })
})

describe('sequence: an `else` outside a block', () => {
  const note = (lang: DiagramLang, src: string) => renderDiagrams(lang, src)[0].note
  const uml = (body: string) => note('plantuml', `@startuml\n${body}\n@enduml`)

  test('is named', () => {
    for (const word of ['else', 'and', 'option']) expect(note('mermaid', `sequenceDiagram\nA->>B: x\n${word} q`)).toBe(`Not drawn: line 3 “${word} q”`)
    for (const word of ['else', 'also']) expect(uml(`A -> B : x\n${word} q`)).toBe(`Not drawn: line 3 “${word} q”`)
    expect(note('mermaid', 'sequenceDiagram\nalt a\nbox b\nA->>B: x\nelse c\nend\nend')).toBeUndefined()
  })
})

describe('PlantUML: `url` and thousands of spaces', () => {
  const note = (lang: DiagramLang, src: string) => renderDiagrams(lang, src)[0].note
  const uml = (body: string) => note('plantuml', `@startuml\n${body}\n@enduml`)

  test('is given up at once', () => {
    const t = performance.now()
    renderDiagrams('plantuml', `@startuml\nA -> B : x\n${`url${' '.repeat(3800)}x\n`.repeat(100)}@enduml`)
    expect(performance.now() - t).toBeLessThan(1000)
    expect(uml('A -> B : x\nurl of A is [[http://example.com]]\nurlfor B [[x]]')).toBeUndefined()
  })
})

describe('the note quotes the line of the file', () => {
  const note = (lang: DiagramLang, src: string) => renderDiagrams(lang, src)[0].note
  const uml = (body: string) => note('plantuml', `@startuml\n${body}\n@enduml`)

  test('not what the reader made of it', () => {
    expect(uml('participant A\nA -> A : x\ncomponent c [\nlong\n]')).toBe('Not drawn: line 4 “component c [”')
    expect(uml('!define X zz\nA -> B : x\nX ??')).toBe('Not drawn: line 4 “X ??”')
  })
})

describe('PlantUML state: concurrent regions', () => {
  const note = (lang: DiagramLang, src: string) => renderDiagrams(lang, src)[0].note
  const uml = (body: string) => note('plantuml', `@startuml\n${body}\n@enduml`)

  test('are boxes of their own in the composite state', () => {
    for (const mark of ['--', '||']) {
      const g = graphOf(parsePlantUml(`@startuml\nstate S {\n[*] --> A\n${mark}\n[*] --> B\n}\n@enduml`)[0])
      const regions = g.clusters.filter((c) => c.parent === 'S')
      expect(regions.length).toBe(2)
      expect([g.nodes.find((n) => n.id === 'A')!.cluster, g.nodes.find((n) => n.id === 'B')!.cluster]).toEqual(regions.map((c) => c.id))
      expect(g.nodes.filter((n) => n.shape === 'start').length).toBe(2)
    }
    expect(uml('[*] --> A\n--\n[*] --> B')).toBe('Not drawn: line 3 “--”')
  })
})

describe('PlantUML and Mermaid: <<stereotype>> labels on arrows and messages (#1365)', () => {
  test('PlantUML use case, class, state, and sequence labels keep guillemets', () => {
    const usecase = graphOf(parsePlantUml('@startuml\n(A) ..> (B) : <<include>>\n(C) ..> (A) : <<extend>>\n(A) --> (D) : <<HTTPS>> port 443\n(A) --> (E) : reads >\n(A) --> (F) : < writes\n(A) --> (G) : <<include>> >\n(A) --> (H) : <b><<code>></b>\n@enduml')[0])
    expect(usecase.edges.map((e) => e.label)).toEqual([
      '«include»',
      '«extend»',
      '«HTTPS» port 443',
      'reads',
      'writes',
      '«include»',
      '«code»',
    ])

    const [rendered] = renderDiagrams('plantuml', '@startuml\n(A) ..> (B) : <<include>>\n(C) ..> (A) : <<extend>>\n@enduml')
    checkSvg(rendered.svg, rendered.w, rendered.h)
    expect(rendered.note).toBeUndefined()
    const shown = texts(rendered.svg)
    expect(shown).toContain('«include»')
    expect(shown).toContain('«extend»')

    const cls = graphOf(parsePlantUml('@startuml\nclass A\nclass B\nA ..> B : <<use>>\n@enduml')[0])
    expect(cls.edges.map((e) => e.label)).toEqual(['«use»'])

    const seq = parsePlantUml('@startuml\nAlice -> Bob : <<create>>\n@enduml')[0]
    expect(seq.t === 'sequence' && seq.seq.events.map((e) => (e.t === 'msg' ? e.text : ''))).toEqual(['«create»'])

    const state = graphOf(parsePlantUml('@startuml\nstate A\nstate B\nA --> B : <<event>>\n@enduml')[0])
    expect(state.edges.map((e) => e.label)).toEqual(['«event»'])
  })

  test('Mermaid sequence, class, state, ER, and flowchart labels keep guillemets without allowing tag injection', () => {
    const seq = parseMermaid('sequenceDiagram\n  Alice->>Bob: <<create>>')
    expect(seq.t === 'sequence' && seq.seq.events.map((e) => (e.t === 'msg' ? e.text : ''))).toEqual(['«create»'])

    const cls = graphOf(parseMermaid('classDiagram\n  A ..> B : <<use>>'))
    expect(cls.edges.map((e) => e.label)).toEqual(['«use»'])

    const state = graphOf(parseMermaid('stateDiagram-v2\n  A --> B : <<trigger>>'))
    expect(state.edges.map((e) => e.label)).toEqual(['«trigger»'])

    const er = graphOf(parseMermaid('erDiagram\n  A ||--o{ B : "<<rel>>"'))
    expect(er.edges.map((e) => e.label)).toEqual(['«rel»'])

    const flow = graphOf(parseMermaid('flowchart LR\n  A -->|<<include>>| B'))
    expect(flow.edges.map((e) => e.label)).toEqual(['«include»'])

    const [safe] = renderDiagrams('mermaid', 'flowchart LR\n  A["<<script>alert(1)</script>>"] --> B')
    checkSvg(safe.svg, safe.w, safe.h)
    expect(safe.svg).not.toContain('<script')
  })
})
