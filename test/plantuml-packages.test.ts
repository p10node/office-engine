import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import type { Graph } from '../src/core/diagram/graph'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const uml = (s: string) => `@startuml\n${s}\n@enduml`

function graph(source: string): Graph {
  const [m, ...more] = parsePlantUml(uml(source))
  if (m.t !== 'graph' || more.length) throw new Error(`expected one graph, got ${[m, ...more].map((x) => x.t)}`)
  return m.graph
}

/** the boxes as `frame / frame / what the box says: its members`, in the order of the text */
function boxes(source: string): string[] {
  const g = graph(source)
  const frame = (id?: string): string => {
    const c = g.clusters.find((x) => x.id === id)
    return c ? `${frame(c.parent)}${c.label || '-'} / ` : ''
  }
  return g.nodes.map((n) => {
    const rows = (n.sections ?? []).slice(1).flatMap((s) => s.rows.map((r) => r.join(' ')))
    return frame(n.cluster) + n.label.replace(/\n/g, ' | ') + (rows.length ? `: ${rows.join(', ')}` : '')
  })
}

/** the links, by what their ends say, each with the frame it is in */
function links(source: string): string[] {
  const g = graph(source)
  const at = boxes(source).map((x) => x.replace(/: .*/, '').replace(/ \/ /g, '/'))
  const name = (id: string) => at[g.nodes.findIndex((n) => n.id === id)] ?? g.clusters.find((c) => c.id === id)?.label ?? `?${id}`
  return g.edges.map((e) => `${name(e.from)} > ${name(e.to)}${e.label ? `: ${e.label}` : ''}`)
}

const texts = (source: string) => {
  const [r] = renderDiagrams('plantuml', uml(source))
  return [...r.svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1]).filter((t) => t !== 'C')
}

describe('PlantUML: a class is one in its package only', () => {
  const two = 'package shop {\n  class Order {\n    total\n  }\n}\npackage archive {\n  class Order {\n    closedAt\n  }\n}\n'

  test('two classes of one name in two packages are two, each with its members', () => {
    // https://plantuml.com/class-diagram, "Namespaces"
    const source = `${two}shop.Order --> archive.Order : is closed`
    expect(boxes(source)).toEqual(['shop / Order: total', 'archive / Order: closedAt'])
    expect(links(source)).toEqual(['shop/Order > archive/Order: is closed'])
    expect(texts(source)).toEqual(expect.arrayContaining(['shop', 'archive', 'total', 'closedAt', 'is closed']))
    // a third one outside of both, and objects
    expect(boxes(`${two}class Order`)).toEqual(['shop / Order: total', 'archive / Order: closedAt', 'Order'])
    expect(boxes('package a {\nobject x {\nv = 1\n}\n}\npackage b {\nobject x {\nv = 2\n}\n}')).toEqual(['a / x: v = 1', 'b / x: v = 2'])
    // and entities, whose rows may begin with a word of components
    expect(boxes('package shop {\nentity Order {\nlabel varchar\n}\n}\npackage archive {\nentity Order {\nfile text\n}\n}')).toEqual(['shop / Order: label varchar', 'archive / Order: file text'])
  })

  test('a name alone is the one thing that has it, in whatever package, or one of the package the line is in', () => {
    const shop = 'package shop {\n  class Order\n}\npackage people {\n  class Customer\n'
    expect(links(`${shop}}\nOrder --> Customer`)).toEqual(['shop/Order > people/Customer'])
    expect(links(`${shop}  Customer --> Order\n}`)).toEqual(['people/Customer > shop/Order'])
    // two have it: one more, of the package this line is in, as PlantUML does
    expect(boxes(`${two}package desk {\n  class Clerk\n  Clerk --> Order\n}`)).toEqual(['shop / Order: total', 'archive / Order: closedAt', 'desk / Clerk', 'desk / Order'])
    // what a line declares is of its package, whoever else has the name, and the parents it names as well
    expect(boxes('class Base\npackage a {\n  class X extends Base\n}')).toEqual(['Base', 'a / X', 'a / Base'])
    expect(boxes('package a {\n  class X\n}\nclass X')).toEqual(['a / X', 'X'])
  })

  test('with its packages a name counts from the outermost, or from where the line stands', () => {
    expect(links(`package shop {\n  package stock {\n    class Item\n  }\n  class Order\n  Order --> stock.Item\n}\nshop.stock.Item --> shop.Order`)).toEqual(['shop/Order > shop/stock/Item', 'shop/stock/Item > shop/Order'])
    // opened twice, and by its whole name
    expect(boxes('package a {\n  class X\n}\npackage a {\n  class Y\n}\npackage a.b {\n  class Z\n}\nclass a.b.W')).toEqual(['a / X', 'a / Y', 'a.b / Z', 'a.b / W'])
    // by its whole name and in the other one, or the other way round: one frame, in that other one
    const [b, ab] = ['package a {\n  package b {\n    class X\n  }\n}', 'package a.b {\n  class Y\n}']
    expect(boxes(`${b}\n${ab}`)).toEqual(['a / b / X', 'a / b / Y'])
    expect(boxes(`${ab}\n${b}`)).toEqual(['a / b / Y', 'a / b / X'])
    // (none stands in itself)
    expect(boxes('package a {\n  together a {\n    class X\n  }\n}\ntogether b {\n  package b {\n    class Y\n  }\n}')).toEqual(['a / X', 'b / Y'])
    // a dot before it: from the outermost
    expect(boxes('class Base\nnamespace net {\n  class Base\n  .Base <|-- Person\n  class Other extends .Base\n}')).toEqual(['Base', 'net / Base', 'net / Person', 'net / Other'])
    expect(links('class Base\nnamespace net {\n  class Base\n  .Base <|-- Person\n  class Other extends .Base\n}')).toEqual(['Base > net/Person', 'Base > net/Other'])
    expect(links('class Base\nnamespace net {\n  class Base\n  note left of .Base : outer\n}')).toEqual(['Base > net/outer'])
    expect(boxes('namespace net {\n  class .Base << .NET >> {\n    x\n  }\n  class ".NET"\n  .Base : y\n}')).toEqual(['Base: x, y', 'net / .NET'])
    expect(texts('class .Base << .NET >>')).toEqual(['«.NET»', 'Base'])
  })

  test('a dot before a name, in letters of every kind and beside numbers in quotes', () => {
    const net = (line: string) => links(`class Base\nclass База\nnamespace net {\n  class Base\n  class База\n  class Order\n  ${line}\n}`)
    expect(net('.База <|-- Order')).toEqual(['База > net/Order'])
    expect(net('Order "1:n" --> .Base')).toEqual(['net/Order > Base'])
    expect(net('Order "0..1" --> "2:n" .Base : of 1:n')).toEqual(['net/Order > Base: of 1:n'])
  })

  test('a name in quotes is what it says, with a space at its end as well', () => {
    const source = 'package plan {\n  class Order\n}\npackage shop {\n  class "Order "\n  Customer --> "Order "\n}'
    expect(links(source)).toEqual(['shop/Customer > shop/Order'])
    expect(boxes('class " A"\n" A" --> B')).toEqual(['A', 'B'])
  })

  test('the sample of the documentation, as in its picture', () => {
    // https://plantuml.com/class-diagram, "Splitting large files": in `net.foo` the name Person is the one of `net.dummy`
    const source = `class BaseClass\nnamespace net.dummy #DDDDDD {\n.BaseClass <|-- Person\nMeeting o-- Person\n.BaseClass <|- Meeting\n}\nnamespace net.foo {\nnet.dummy.Person  <|- Person\n.BaseClass <|-- Person\nnet.dummy.Meeting o-- Person\n}\nBaseClass <|-- net.unused.Person`
    expect(boxes(source)).toEqual(['BaseClass', 'net.dummy / Person', 'net.dummy / Meeting', 'net.foo', 'net.unused.Person'])
    expect(links(source)).toEqual([
      'BaseClass > net.dummy/Person', 'net.dummy/Meeting > net.dummy/Person', 'BaseClass > net.dummy/Meeting',
      'net.dummy/Person > net.dummy/Person', 'BaseClass > net.dummy/Person', 'net.dummy/Meeting > net.dummy/Person', 'BaseClass > net.unused.Person',
    ])
  })

  test('a class shows its name without the packages that are drawn around it', () => {
    expect(boxes('class com.shop.Order\npackage com.shop {\n  class Item\n}\ncom.shop.Order --> com.shop.Item')).toEqual(['com.shop.Order', 'com.shop / Item'])
    expect(boxes('package com.shop {\n  class Item\n}\nclass com.shop.Order\nclass com.desk.Clerk')).toEqual(['com.shop / Item', 'com.shop / Order', 'com.desk.Clerk'])
    // the text in quotes stays what it is
    expect(boxes('package shop {\n  class "The order" as Order\n}\nshop.Order --> Item')).toEqual(['shop / The order', 'Item'])
  })

  test('a link that comes before the package puts the class into it', () => {
    const source = 'shop.Order --> Customer\npackage shop {\n  class Order\n}'
    expect(boxes(source)).toEqual(['shop / Order', 'Customer'])
    expect(links(source)).toEqual(['shop/Order > Customer'])
  })

  test('notes, members and `together` in packages', () => {
    const source = 'package a {\n  class X\n  note "of a" as N\n  N .. X\n}\npackage b {\n  class X\n  note "of b" as N\n  N .. X\n}'
    expect(boxes(source)).toEqual(['a / X', 'a / of a', 'b / X', 'b / of b'])
    expect(links(source)).toEqual(['a/of a > a/X', 'b/of b > b/X'])
    expect(boxes('package shop {\n  class Order\n}\nshop.Order : total\nshop.Order : pay()\nOrder : paid')).toEqual(['shop / Order: total, paid, pay()'])
    expect(boxes('com.shop.Order : total')).toEqual(['com.shop.Order: total'])
    // `together` is no package
    expect(boxes('package shop {\n  together {\n    class Order\n    class Item\n  }\n}\nshop.Order --> shop.Item\nclass shop.Order {\n  total\n}')).toEqual(['shop / - / Order: total', 'shop / - / Item'])
  })
})

test('PlantUML: the dots before a direction are those of the line', () => {
  // https://plantuml.com/class-diagram, "Changing arrows orientation"
  expect(links('class A\nclass B\nA .down. B : sees\nA .r. "1" C\nA .do.> D')).toEqual(['A > B: sees', 'A > C', 'A > D'])
  // (`o` and `x` are heads there, and names elsewhere)
  expect(links('class A\nclass B\nA .down.o B\nA .ri.x B\nA .o B\nA .x B')).toEqual(Array(4).fill('A > B'))
  expect(links('class o\npackage p {\n  class o\n  .o <|-- A\n  A --> .o : runs\n}')).toEqual(['o > p/A', 'p/A > o: runs'])
})

describe('PlantUML: what parts a name', () => {
  test('`set separator` names another sign, `none` takes it away', () => {
    // https://plantuml.com/class-diagram, "Automatic package creation"
    const source = (sep: string, set = `set separator ${sep}`) => `${set}\npackage shop {\n  class Order\n}\nclass shop${sep}Order\nclass v1.0`
    expect(boxes(source('::'))).toEqual(['shop / Order', 'v1.0'])
    expect(boxes(source('.', ''))).toEqual(['shop / Order', 'v1.0'])
    expect(boxes('set separator none\npackage shop {\n  class Order\n}\npackage desk {\n  class Order\n}\nclass shop.Order')).toEqual(['shop / Order', 'desk', 'shop.Order'])
    // before a name: from the outermost
    expect(links('set separator ::\npackage shop {\n  class Order\n}\npackage desk {\n  class Order\n  Clerk --> ::shop::Order\n}')).toEqual(['desk/Clerk > shop/Order'])
  })

  test('among use cases and components a name is one in the whole text', () => {
    expect(boxes('package shop {\n  [Order]\n}\npackage desk {\n  [Clerk]\n  [Order]\n}\n[shop.Order] --> [Order]')).toEqual(['shop / Order', 'desk / Clerk', 'shop.Order'])
    expect(links('rectangle a {\n  (pay)\n}\nactor b\nb --> (pay)\nb --> a')).toEqual(['b > a/pay', 'b > a'])
    expect(boxes('node web.1 {\n  artifact app.war\n}\napp.war --> db.1')).toEqual(['web.1 / app.war', 'db.1'])
    expect(boxes('node web {\n  together {\n    [a]\n    [b]\n  }\n}\n[a] --> [b]')).toEqual(['web / - / a', 'web / - / b'])
    // (and a dot before it is a part of it)
    expect(links('[app] --> .env\n.env --> (read)')).toEqual(['app > .env', '.env > read'])
    // `json` and `map` stand among them too
    expect(links('package infra {\n  component web.server\n}\njson Ports {\n  "web": 1\n}\nweb.server --> Ports')).toEqual(['infra/web.server > Ports'])
    // and they have no members: a line of a dot and its text
    expect(links('[web]\nweb.server : runs on')).toEqual(['web > server: runs on'])
  })

  test('a number or a word with a dot at its end is no name of a package', () => {
    expect(boxes('class A\nclass "0..*" as many\nclass B.\nA --> many')).toEqual(['A', '0..*', 'B.'])
    expect(links('class A\nA --> B : runs on .NET')).toEqual(['A > B: runs on .NET'])
  })
})

test('PlantUML: a class declared twice keeps the members of both', () => {
  // also by its whole name from inside its package, as generators write it, and with members given before the body
  expect(boxes('class Order {\n  total\n  pay()\n}\nclass Order {\n  paid\n}')).toEqual(['Order: total, pay(), paid'])
  expect(boxes('package shop {\n  class Order {\n    total\n  }\n  class shop.Order {\n  }\n}')).toEqual(['shop / Order: total'])
  expect(boxes('Order : total\nOrder : pay()\nclass Order {\n  paid\n}\nOrder : sent')).toEqual(['Order: total, pay(), paid, sent'])
  expect(boxes('class Order {\n  total\n  ..ways to pay..\n  card\n}\nclass Order\nclass Order {\n  cash\n}')).toEqual(['Order: total, card, cash'])
  // and its name and types: programs declare `class "Path" as C_12` first and its members later
  expect(boxes('class "Path" as C_12\nclass C_12 {\n  join()\n}\nclass List<T>\nclass List {\n  size()\n}')).toEqual(['Path: join()', 'List<T>: size()'])
  // a new page tells of it anew: all pages are one drawing
  expect(boxes('class Order {\n  total\n}\nnewpage\nclass Order {\n  total\n  paid\n}')).toEqual(['Order: total, paid'])
})

test('PlantUML: the names of packages stay text', () => {
  const evil = '<script>alert(1)</script><img src=x onerror=alert(1)>&lt;b&gt;'
  for (const source of [`package "${evil}" {\nclass "${evil}"\n}\npackage b {\nclass "${evil}"\n}`, `set separator /\nclass "a/${evil}"\nclass b/a\n"${evil}" --> b/a`]) {
    const { svg } = renderDiagrams('plantuml', uml(source))[0]
    expect(svg).not.toMatch(/<(?:script|img|b)\b/)
    expect(svg).not.toMatch(/&(?!lt;|gt;|quot;|amp;)/)
  }
})

test('PlantUML: names of thousands of packages are read quickly', () => {
  const deep = 'a.'.repeat(1900)
  const source = [`class ${deep}Z`, ...Array.from({ length: 100 }, (_, k) => `class ${deep}b${k}.Z${k}`), ...Array.from({ length: 15000 }, () => 'Z : x')].join('\n')
  const t = performance.now()
  const g = graph(source)
  expect(g.nodes.length).toBe(101)
  expect(performance.now() - t).toBeLessThan(3000)
})
