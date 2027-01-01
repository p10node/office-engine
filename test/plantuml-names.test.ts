import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const uml = (s: string) => `@startuml\n${s}\n@enduml`

/** the texts of the one drawing of `source`, in the order they are drawn, and its note */
function drawn(source: string) {
  const [r, ...more] = renderDiagrams('plantuml', source.startsWith('@start') ? source : uml(source))
  expect(more).toEqual([])
  const texts = [...r.svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1].replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'))
  return { texts, note: r.note, svg: r.svg }
}

/** the nodes, containers and links of a graph */
function graph(source: string) {
  const [m] = parsePlantUml(uml(source))
  if (m.t !== 'graph') throw new Error(`expected a graph, got ${m.t}`)
  const { nodes, clusters, edges } = m.graph
  return {
    nodes: Object.fromEntries(nodes.map((n) => [n.id, n.label])),
    boxes: Object.fromEntries(clusters.map((c) => [c.id, c.label])),
    links: edges.map((e) => `${e.from} > ${e.to}`),
    all: m.graph,
  }
}

describe('PlantUML: text in angle brackets', () => {
  test('type arguments are text, in members, names, messages, notes and actions', () => {
    const cls = drawn('class Service {\n  +List<String> names\n  +Map<String, Integer> find(List<Order> orders)\n  +<T extends Item> T first(Box<? super T> b)\n}\nclass "Box<Item>" as B\nnote right of B : a Box<T>\nService "Set<1>" --> B : uses Map<K, V>')
    for (const t of ['+List<String> names', '+Map<String, Integer> find(List<Order> orders)', '+<T extends Item> T first(Box<? super T> b)', 'Box<Item>', 'a Box<T>', 'Set<1>', 'uses Map<K, V>']) expect(cls.texts).toContain(t)
    // https://plantuml.com/object-diagram, "Map table or associative array"
    expect(drawn('map "map: Map<Integer, String>" as users {\n 1 => Alice\n 2 => Bob\n}').texts).toContain('map: Map<Integer, String>')
    expect(drawn('Client -> Server : getAll()\nServer --> Client : List<Order>').texts).toContain('List<Order>')
    expect(drawn('[Queue<Job>] --> [Worker]').texts).toContain('Queue<Job>')
    expect(drawn('start\n:read List<String>;\nstop').texts).toContain('read List<String>')
    expect(drawn('[*] --> A : next<T>\nA : items <T>').texts).toEqual(expect.arrayContaining(['next<T>', 'items <T>']))
    expect(drawn('@startmindmap\n* template <typename T>\n** Pair<A>\n@endmindmap').texts).toEqual(['template <typename T>', 'Pair<A>'])
  })

  test('the tags PlantUML reads are still not drawn', () => {
    const looks = '<b>bold</b> <i>italic</i> <u:red>under</u> <s>struck</s> <w:#00f>wave</w> <back:yellow|blue>ground</back> <color:red>red</color> <color #f00>hex</color> <size:18>big</size> <font color=red>font</font> <font:mono>mono</font> x<sub>1</sub><sup>2</sup> <plain>plain</plain> <B>BOLD</B>'
    expect(drawn(`A -> B : ${looks}`).texts).toContain('bold italic under struck wave ground red hex big font mono x12 plain BOLD')
    expect(drawn('rectangle "<b>One<br>two\\n<color:blue>three" as r').texts).toEqual(['One', 'two', 'three'])
    // the side a line, or a cell of a table, stands at
    expect(drawn('note as N\n<r>right\n|= <#silver><c> middle | <r>end |\nend note').texts).toEqual(['right', '|= <#silver> middle | end |'])
    // a look nothing follows is text, as an unknown tag is
    expect(drawn('class A {\n  Optional<u>\n  Stack<s>\n  <beer> glass\n}').texts).toEqual(['A', 'Optional<u>', 'Stack<s>', '<beer> glass'])
    // in capital letters it reads these, but not `<W>`, `<SIZE:20>`, `<COLOR:red>`
    expect(drawn('A -> B : <STRIKE>a</STRIKE> <DEL>b</DEL> <Plain>c</Plain> <BACK:yellow>d</BACK> Map<W> e').texts).toContain('a b c d Map<W> e')
  })

  test('words that only begin as a tag does are text', () => {
    const samples = ['upload(<size in bytes>)', 'pick <color or shape> first', 'search(<text to find>)', 'code=<code> end', 'x<sub> and <math>']
    for (const s of samples) expect(drawn(`A -> B : ${s}`).texts).toContain(s)
    expect(drawn('A -> B : <size 20>a</size> <color red>b</color> <text:x>c</text> H<sub>2</sub>O <code>d</code>').texts).toContain('a b c H2O d')
  })

  test('characters are written by their number', () => {
    // https://plantuml.com/creole, "Special characters"
    expect(drawn('Bob -> Alice : this is <U+221E> long\nAlice -> Bob : this is also &#8734; long\nBob -> Alice : <U+1F600> & #1234; &amp;').texts).toEqual(expect.arrayContaining(['this is ∞ long', 'this is also ∞ long', '😀 & #1234; &']))
    expect(drawn('A -> B : <U+110000> and <U+D800>.').texts).toContain('<U+110000> and .')
  })

  test('`~` makes text of a mark or a tag', () => {
    // https://plantuml.com/creole, "Escape character"
    const samples = ['~**bold**', '~//italics//', '~""monospaced""', '~--stroked--', '~__underlined__', '~<b>bold</b>', '~<color:red>red</color>', '~<U+221E>']
    for (const s of samples) expect(drawn(`A -> B : This is ${s}.`).texts).toContain(`This is ${s.slice(1)}.`)
    expect(drawn('A -> B : ~<b>one</b> <b>two</b> ~~waved~~ in ~/files').texts).toContain('<b>one</b> two waved in ~/files')
  })

  test('what a stranger writes there stays text', () => {
    const evil = ['<script>alert(1)</script>', '<img onerror=alert(1) src=x>', '<svg onload=alert(1)>', '"><script>x</script>', '&lt;script&gt;', '<U+3C>script<U+3E>', '~<script>', '&#60;img onerror=x&#62;']
    for (const e of evil)
      for (const src of [`A -> B : ${e}`, `"${e.replace(/"/g, '')}" -> B : x`, `class A {\n ${e}\n}`, `rectangle "${e.replace(/"/g, '')}" <<${e}>> as r`, `start\n:${e};\nstop`, `[*] --> A : ${e}`, `title Of ${e}\n[x]`, `portin "${e.replace(/"/g, '')}" as p`]) {
        const { svg } = drawn(src)
        expect(svg).not.toMatch(/<(?!\/?(?:svg|rect|text|path|line|circle|ellipse|polygon|polyline)\b)/)
        expect(svg.replace(/>[^<]*</g, '><')).not.toMatch(/on(?:error|load)/)
      }
    expect(drawn('A -> B : <script>alert(1)</script>').texts).toContain('<script>alert(1)</script>')
  })

  test('long lines of them are read in time', () => {
    const line = (s: string) => s.repeat(Math.ceil(3900 / s.length)).slice(0, 3900)
    for (const s of ['<b>', '~<b>', '</b>', '<<', '<<a', '<<a>>', '<font ', '<font  ', '|= <r>', '~', '<U+0', '<#aaa>']) {
      const t = performance.now()
      drawn(`class A {\n${Array(60).fill('x ' + line(s)).join('\n')}\n}\nrectangle r1 ${line(s)} as x\nrectangle r2 ${line(s)}>>`)
      expect(performance.now() - t).toBeLessThan(3000)
    }
  })
})

describe('PlantUML: a stereotype between a name and its `as`', () => {
  test('of an element', () => {
    // https://plantuml.com/component-diagram, "Using Sprite in Stereotype"
    const g = graph('rectangle "End to End\\nbusiness process" <<$businessProcess>> {\n rectangle "inner process 1" <<$businessProcess>> as src\n rectangle "inner process 2" <<$businessProcess>> as tgt\n src -> tgt\n}')
    expect(g.nodes).toEqual({ src: 'inner process 1\n«$businessProcess»', tgt: 'inner process 2\n«$businessProcess»' })
    expect(g.links).toEqual(['src > tgt'])
    expect(graph('actor "Guest" <<Human>> as g\nusecase (Pay) <<Main>> as UC\ndatabase db <<SQL>> as "Order store"\ng --> UC').nodes).toEqual({ g: 'Guest\n«Human»', UC: 'Pay\n«Main»', db: 'Order store\n«SQL»' })
  })

  test('of an element written in its signs', () => {
    const g = graph('[Order service] <<Service>> as os\n(Use it) <<Case>> as u\n:Guest: <<Human>> as h\nh --> u\nu --> os')
    expect(g.nodes).toEqual({ os: 'Order service\n«Service»', u: 'Use it\n«Case»', h: 'Guest\n«Human»' })
    expect(g.all.nodes.map((n) => n.shape)).toEqual(['component', 'ellipse', 'actor'])
    expect(g.links).toEqual(['h > u', 'u > os'])
  })

  test('of a container', () => {
    const g = graph('package "Order service" <<Service>> as os #red {\n  [api]\n}\nrectangle ps <<Service>> as "Pay service" {\n  [pay]\n}\nos --> ps')
    expect(g.boxes).toEqual({ os: '«Service»\nOrder service', ps: '«Service»\nPay service' })
    expect(g.all.clusters[0].style?.fill).toBe('red')
    expect(g.links).toEqual(['os > ps'])
    expect(drawn('package "A" <<Service>> as a {\n  [x]\n}').note).toBeUndefined()
  })

  test('tags may stand behind it', () => {
    const g = graph('package p <<Layer>> $shown {\n  class A <<Entity>> $shown $new\n}\ncomponent C <<Part>> $shown as c')
    expect(g.boxes).toEqual({ p: '«Layer»\np' })
    expect(Object.keys(g.nodes)).toEqual(['A', 'c'])
  })
})

describe('PlantUML: names', () => {
  test('a container is called what stands in quotes after its `as`', () => {
    // https://plantuml.com/deployment-diagram, "Mixing ... with other elements": `artifact e1 as "artifact" {`
    const g = graph('artifact e1 as "artifact" {\n  file f1\n}\nnode e2 as "Two words" {\n  file f2\n}\ne1 --> e2')
    expect(g.boxes).toEqual({ e1: 'artifact', e2: 'Two words' })
    expect(Object.keys(g.nodes)).toEqual(['f1', 'f2'])
    expect(g.links).toEqual(['e1 > e2'])
  })

  test('several stereotypes stand on a line each, without the letter of a spot', () => {
    expect(graph('rectangle A <<One>> <<Two>>\n[B] <<(S,#FF7700) Spot>> <<List<T>>>').nodes).toEqual({ A: 'A\n«One»\n«Two»', B: 'B\n«Spot»\n«List<T>»' })
    expect(drawn('class C <<(E,red) Entity>> <<Aggregate>>').texts).toEqual(['«Entity»', '«Aggregate»', 'C'])
    // (`<<Cloud>>` says how the container is drawn)
    expect(graph('package p <<Cloud>> <<One>> <<Two>> {\n  [x]\n}').boxes).toEqual({ p: '«One»\n«Two»\np' })
    // a sign between them is not drawn
    expect(graph('class Film <<Model>>, <<Record>> {\n  year\n}\n[C] <<Model>>/<<Record>> as c').nodes).toMatchObject({ c: 'C\n«Model»\n«Record»' })
    expect(drawn('class Film <<Model>>, <<Record>> {\n  year\n}').texts).toEqual(['«Model»', '«Record»', 'Film', 'year'])
    // one in a quoted name is text
    expect(graph('rectangle "a <<b>> c" as r <<S>>').nodes).toEqual({ r: 'a «b» c\n«S»' })
  })

  test('ports have theirs beside them', () => {
    // https://plantuml.com/component-diagram, "Port"
    const g = graph('component C {\n  portin p1\n  portin "Second <b>port</b>" as p2\n  component c1\n  portout po1\n}\np1 --> c1\nc1 --> po1')
    expect(g.all.nodes.map((n) => [n.id, n.shape, n.xlabel])).toEqual([['p1', 'point', 'p1'], ['p2', 'point', 'Second port'], ['c1', 'component', undefined], ['po1', 'point', 'po1']])
    expect(drawn('component C {\n  port p1\n  port p2\n}').texts).toEqual(['C', 'p1', 'p2'])
  })

  test('so have the points where a state is entered and left', () => {
    // https://plantuml.com/state-diagram, "Point"
    expect(drawn('state Somp {\n  state entry1 <<entryPoint>>\n  state sin\n  state "Way out" as exitA <<exitPoint>>\n  entry1 --> sin\n  sin --> exitA\n}\n[*] --> entry1').texts).toEqual(['Somp', 'sin', 'entry1', 'Way out'])
    expect(drawn('state s1 as "Start 1" <<start>>\nstate c1 <<choice>>\ns1 --> c1\nc1 --> A').texts).toEqual(['A'])
  })

  test('their marks are read where only a message, a note or a link says them', () => {
    expect(drawn('"<b>Bob</b>" -> "Order\\nservice" : hi\nnote over "__Eve__" : x').texts).toEqual(['hi', 'x', 'Bob', 'Bob', 'Order', 'service', 'Order', 'service', 'Eve', 'Eve'])
    expect(drawn('[*] --> "Order\\n<i>queue</i>"').texts).toEqual(['Order', 'queue'])
  })

  test('of a class or a state with a text may have several lines', () => {
    const lines = (src: string) => graph(src).all.nodes[0].sections![0].rows
    expect(lines('class "Order\\nservice" as os {\n  id : int\n}')).toEqual([['Order'], ['service']])
    expect(lines('state "Order\\nservice" as os\nos : waits')).toEqual([['Order'], ['service']])
  })
})
