import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const uml = (s: string) => `@startuml\n${s}\n@enduml`

/** the one drawing of `source`: its texts, where each of them stands, how many lines and marks it has, and its note */
function drawn(source: string) {
  const [r, ...more] = renderDiagrams('plantuml', uml(source))
  expect(more).toEqual([])
  const un = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&')
  const at = [...r.svg.matchAll(/<text x="([\d.]+)" y="([\d.]+)"[^>]*>([^<]*)<\/text>/g)].map((m) => [un(m[3]), Number(m[1]), Number(m[2])] as const)
  const count = (tag: string) => r.svg.match(new RegExp(`<${tag} `, 'g'))?.length ?? 0
  return { texts: at.map(([t]) => t), places: Object.fromEntries(at.map(([t, x, y]) => [t, [x, y]])), lines: count('path'), marks: count('polygon'), points: count('circle'), svg: r.svg, note: r.note }
}

/** the links of a graph, `A > B`, those that are not drawn in brackets, and with their texts behind a colon */
function links(source: string) {
  const [m] = parsePlantUml(uml(source))
  if (m.t !== 'graph') throw new Error(`expected a graph, got ${m.t}`)
  return m.graph.edges.map((e) => {
    const s = `${e.from} > ${e.to}${e.label ? `: ${e.label.replace(/\n/g, ' / ')}` : ''}`
    return e.line === 'hidden' || e.line === 'none' ? `(${s})` : s
  })
}

describe('PlantUML: a link with `[hidden]` is not drawn', () => {
  test('between classes, with its label, and its ends stand where a link puts them', () => {
    // https://plantuml.com/class-diagram, "Help on layout"
    const source = (link: string) => `class Order\nclass Customer\nclass Invoice\nOrder --> Customer : of\nCustomer ${link} Invoice : never read`
    const d = drawn(source('-[hidden]->'))
    expect(d.texts).toEqual(['Order', 'Customer', 'Invoice', 'of'])
    expect([d.lines, d.marks, d.note]).toEqual([1, 1, undefined])
    // (one below the other, as with the link drawn, and not side by side)
    expect(d.places.Invoice[1]).toBeGreaterThan(d.places.Customer[1])
    expect(drawn(source('-->')).lines).toBe(2)
    // any of its styles may say so
    for (const link of ['-[#red,hidden]->', '-[hidden;thickness=3]-', '.[HIDDEN].>', '<|-[hidden]-', '"1" *-[hidden]- "0..*"']) expect(drawn(source(link)).texts).toEqual(['Order', 'Customer', 'Invoice', 'of'])
    // a note on it is not seen either; a name that only has the word in it is no style
    expect(drawn('class A\nclass B\nA -[hidden]- B\nnote on link : gone').texts).toEqual(['A', 'B'])
    expect(drawn('[a] --> [hidden] : seen').texts).toEqual(['a', 'hidden', 'seen'])
  })

  test('between elements, containers and use cases', () => {
    const d = drawn('node Web {\n  [Shop]\n}\ndatabase Store\nactor Guest\nWeb -[hidden]- Store\nGuest --> (Buy)\n(Buy) -[hidden]-> (Pay)\n[Shop] --> Store : reads')
    expect(d.texts).toEqual(expect.arrayContaining(['reads', 'Web', 'Shop', 'Store', 'Guest', 'Buy', 'Pay']))
    expect(d.marks).toBe(2)
    expect(links('[A] -[hidden]right- [B]\n[A] --> [C]')).toEqual(['(A > B)', 'A > C'])
  })

  test('between states', () => {
    // https://plantuml.com/state-diagram, "Inline color": `Site -[hidden]-> Controller`
    expect(links('[*] --> Draft\nDraft -[hidden]-> Sent : nothing\nSent -down[#blue,hidden]-> Paid\nPaid -[#green]-> [*]')).toEqual(['__start > Draft', '(Draft > Sent)', '(Sent > Paid)', 'Paid > __end'])
    expect(drawn('state A\nstate B\nA -[hidden]-> B : nothing').texts).toEqual(['A', 'B'])
  })

  test('between actions, where its text is seen', () => {
    // https://plantuml.com/activity-diagram-beta, "Arrows": "It's also possible to have dotted, dashed, bold or hidden arrows"
    const d = drawn('start\n:one;\n-[hidden]->\n:two;\n-[#red,hidden]-> then;\n:three;\nstop')
    expect(d.texts).toEqual(['one', 'two', 'three', 'then'])
    expect([d.lines, d.marks]).toEqual([2, 2])
    expect(d.places.two[1]).toBeGreaterThan(d.places.one[1])
    // at a branch its name is, and the other arrows are drawn
    expect(links('start\nif (paid?) then (yes)\n-[hidden]->\n:ship;\nelse (no)\n:wait;\n-[hidden]->\nendif\n:end;')).toEqual(['a0 > a1', '(a1 > a2: yes)', 'a1 > a3: no', 'a2 > a4', '(a3 > a4)'])
    // (a loop back to the condition it left)
    expect(drawn('while (more?) is (yes)\n-[hidden]->\nendwhile\n:end;').lines).toBe(drawn('while (more?) is (yes)\nendwhile\n:end;').lines - 1)
    // (`;` parts lines that are drawn side by side: it is hidden where each of them is)
    expect(links('start\n:one;\n-[#red;hidden]-> go;\n:two;\n-[hidden;#red,hidden]->\n:three;')).toEqual(['a0 > a1', 'a1 > a2: go', '(a2 > a3)'])
  })
})

test('PlantUML: the style of a link may stand behind its direction', () => {
  // as in `S1 -left[#yellow]-> S3` of https://plantuml.com/state-diagram, "Change line color and style"
  const d = drawn('class A\nclass B\nclass C\nA -left[hidden]- B\nA -down[#red,dashed]-> C : to C\nB .up[#blue].> C\nB =r[thickness=2]= C')
  expect(d.note).toBeUndefined()
  expect([d.lines, d.marks]).toEqual([3, 2])
  expect(d.texts).toEqual(['A', 'B', 'C', 'to C'])
  // one of nothing but such links is drawn
  expect(links('A -left[#red]-> B')).toEqual(['B > A'])
  expect(links('state S\nS -right[#red]-> T : go')).toEqual(['S > T: go'])
})

test('PlantUML: a link of a class that is called as an element is, with a number at its end', () => {
  // (without the number it was one before)
  expect(drawn('class Person\nclass Car\nPerson "1" --> "0..*" Car : drives').texts).toEqual(['Person', 'Car', 'drives', '0..*', '1'])
  const names = ['Actor', 'Node', 'Database', 'File', 'Queue', 'Stack', 'Card', 'Label', 'Agent', 'Process', 'Action', 'State', 'Component', 'Control', 'Port', 'Package']
  for (const name of names) expect(links(`class ${name}\nclass Item\n${name} "1" *-- "0..*" Item : holds`)).toEqual([`${name} > Item: holds`])
  expect(drawn('class Person\nclass Car\nPerson "1"/"driver" --> "0..*"/cars Car').texts).toEqual(['Person', 'Car', '0..* / cars', '1 / driver'])
  // what declares an element does so still
  expect(drawn('person "1 - 2" as p\nnode "a --> b"\nactor "x"').texts).toEqual(['1 - 2', 'a --> b', 'x'])
})

describe('PlantUML: an association class `(A, B) .. C` hangs on the link between A and B', () => {
  const school = 'class Student\nclass Course\nclass Enrollment\n'

  test('the link is parted at a point, and the class is linked with that', () => {
    // https://plantuml.com/class-diagram, "Association classes"
    const source = `${school}Student "0..*" - "1..*" Course : takes\n(Student, Course) .. Enrollment`
    expect(links(source)).toEqual(['Student > __point0: takes', '__point0 > Course', '__point0 > Enrollment'])
    const d = drawn(source)
    expect(d.texts).toEqual(['Student', 'Course', 'Enrollment', 'takes', '0..*', '1..*'])
    expect([d.lines, d.points, d.note]).toEqual([3, 1, undefined])
    // (no use case of that name)
    expect(d.svg).not.toContain('<ellipse')
  })

  test('the marks stay at their ends, and the association class may be named first', () => {
    const [m] = parsePlantUml(uml(`${school}Course "1" *-- "many" Student\nEnrollment .. (Student , Course)`))
    if (m.t !== 'graph') throw new Error('expected a graph')
    const [a, z, c] = m.graph.edges
    expect([a.from, a.tail, a.tailLabel, a.head, a.headLabel]).toEqual(['Course', 'diamond', '1', 'none', undefined])
    expect([z.to, z.head ?? 'none', z.headLabel, z.tail ?? 'none']).toEqual(['Student', 'none', 'many', 'none'])
    expect([c.from, c.to, c.line]).toEqual(['Enrollment', '__point0', 'dashed'])
    expect(links(`${school}Student --> Course\n(Student, Course) .. Enrollment`)[1]).toBe('__point0 > Course')
    expect(drawn(`${school}Student --> Course\n(Student, Course) .. Enrollment`).marks).toBe(1)
  })

  test('a class with itself, a second class on one link, and two couples', () => {
    expect(links('class Station\nclass Crossing\nStation "0..1" -- "0..1" Station : next\n(Station, Station) . Crossing')).toEqual(['Station > __point0: next', '__point0 > Station', '__point0 > Crossing'])
    // (the second one has a line of its own)
    expect(links(`${school}class Grade\nStudent -- Course\n(Student, Course) .. Enrollment\n(Student, Course) .. Grade`)).toEqual(['Student > __point0', '__point0 > Course', '__point0 > Enrollment', 'Student > __point1', '__point1 > Course', '__point1 > Grade'])
    expect(links('class A\nclass B\nclass C\nclass D\nA -- B\nC -- D\n(A, B) .. (C, D) : pair')).toEqual(['A > __point0', 'C > __point1', '__point0 > B', '__point1 > D', '__point0 > __point1: pair'])
    // without a link between the two there is one now
    expect(links(`${school}(Student, Course) .. Enrollment`)).toEqual(['Student > __point0', '__point0 > Course', '__point0 > Enrollment'])
    // (classes that no line declares are classes too)
    expect(links('Student -- Course\n(Student, Course) .. Enrollment')).toEqual(['Student > __point0', '__point0 > Course', '__point0 > Enrollment'])
  })

  test('the point is in the package of both, and is what a note without a name is of', () => {
    const [m] = parsePlantUml(uml('package school {\n  class A\n  class B\n  A -- B\n}\nclass C\n(A, B) .. C\nnote right : of the link'))
    if (m.t !== 'graph') throw new Error('expected a graph')
    expect(m.graph.nodes.find((n) => n.id === '__point0')).toMatchObject({ shape: 'point', label: '', cluster: 'school' })
    expect(m.graph.edges.at(-1)).toMatchObject({ from: '__point0', to: '__note0' })
  })

  test('elsewhere `(A, B)` is a use case', () => {
    expect(drawn('actor User\nusecase Create\nusecase Update\nUser --> (Create, Update)').texts).toEqual(['User', 'Create', 'Update', 'Create, Update'])
    expect(drawn('class A\nclass B\n(A, B) as both\nboth --> A').texts).toEqual(['A', 'B', 'A, B'])
    expect(links('class A\n(A, Unknown) .. C')).toEqual(['A, Unknown > C'])
    // (boxes that look as classes do are none where the text has components, use cases or actors)
    expect(links('rectangle Order\nrectangle Invoice\ncomponent Billing\n(Order, Invoice) --> Billing')).toEqual(['Order, Invoice > Billing'])
    expect(links('[Shop] --> Create\n[Shop] --> Update\nUser --> (Create, Update)')).toEqual(['Shop > Create', 'Shop > Update', 'User > Create, Update'])
    expect(links('card A\ncard B\nA -- B\n(A, B) .. C')).toEqual(['A > B', 'A, B > C'])
  })
})

test('PlantUML: the texts at hidden and parted links stay escaped', () => {
  const evil = '<script>alert(1)</script><img src=x onerror=alert(1)> &lt;b&gt; & "q"'
  for (const source of [`start\n:one;\n-[hidden]-> ${evil};\n:two;`, `class A\nclass B\nclass C\nA "${evil.replace(/"/g, '')}" -left[#red]- B : ${evil}\n(A, B) .. C : ${evil}`, `class A\nclass B\nA -[${evil},hidden]- B : ${evil}`]) {
    const { svg } = drawn(source)
    expect(svg).not.toMatch(/<(?:script|img|b)\b/)
    expect(svg).not.toMatch(/&(?!lt;|gt;|quot;|amp;)/)
  }
})

test('PlantUML: thousands of hidden links and association classes are quick', () => {
  const started = performance.now()
  const classes = Array.from({ length: 1400 }, (_, k) => `class C${k}`).join('\n')
  const chain = Array.from({ length: 1399 }, (_, k) => `C${k} ${k % 2 ? '-[hidden]-' : '--'} C${k + 1}`).join('\n')
  const hang = Array.from({ length: 1399 }, (_, k) => `(C${k}, C${k + 1}) .. C${(k * 7) % 1400}`).join('\n')
  const [m] = parsePlantUml(uml(`${classes}\n${chain}\n${hang}`))
  if (m.t !== 'graph') throw new Error('expected a graph')
  expect([m.graph.nodes.length, m.graph.edges.length]).toEqual([2799, 4197])
  expect(performance.now() - started).toBeLessThan(3000)
  // what never ends a link is not tried again and again
  for (const l of [`A -left${'['.repeat(3900)}`, `A -[${'hidden,'.repeat(550)}`, `(${'A,'.repeat(1900)} .. B`, `${'-['.repeat(1900)} B`]) {
    const t = performance.now()
    renderDiagrams('plantuml', uml(`class A\nclass B\nA -- B\n${l}`))
    expect(performance.now() - t).toBeLessThan(2000)
  }
})
