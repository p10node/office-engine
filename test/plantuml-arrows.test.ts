import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const uml = (s: string) => `@startuml\n${s}\n@enduml`

/** the messages of a sequence diagram (`1 A > B: text`, those that are not drawn in brackets), its participants, and its picture */
function sequence(source: string) {
  const [r, ...more] = renderDiagrams('plantuml', uml(source))
  expect(more).toEqual([])
  const [m] = parsePlantUml(uml(source))
  if (m.t !== 'sequence') throw new Error(`expected a sequence diagram, got ${m.t}`)
  const messages = m.seq.events.flatMap((e) => (e.t === 'msg' ? [e] : []))
  return {
    messages: messages.map((e) => {
      const s = `${e.num ? `${e.num} ` : ''}${e.from} > ${e.to}: ${e.text}`
      return e.hidden ? `(${s})` : s
    }),
    /** the lines and heads of the messages */
    arrows: messages.map((e) => `${e.dashed ? 'dashed' : 'plain'} ${e.both ? 'both ' : ''}${e.head}`),
    participants: m.seq.participants.map((p) => (p.label === p.id ? p.id : `${p.id} = ${p.label}`)),
    events: m.seq.events,
    ...r,
  }
}

/** the links of a drawing of boxes, `A > B` */
const links = (source: string) => {
  const [m] = parsePlantUml(uml(source))
  return m.t === 'graph' ? m.graph.edges.map((e) => `${e.from} > ${e.to}`) : m.t
}

/** the texts of a picture */
const texts = (svg: string) => [...svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1])
/** the life lines that run, from top to bottom: where each begins and ends */
const bars = (svg: string) => [...svg.matchAll(/<rect x="[\d.]+" y="([\d.]+)" width="10" height="([\d.]+)"/g)].map((m) => [Number(m[1]), Number(m[1]) + Number(m[2])]).sort((a, b) => a[0] - b[0])

describe('PlantUML sequence: the color or style of an arrow', () => {
  test('may stand right behind its head or a name', () => {
    // https://plantuml.com/sequence-diagram, "Change arrow color"
    const s = sequence('A -[#red]> B : one\nA <[#red]- B : two\nA <<[#0000FF]-- B : three\nA <-[#red] B : four\nA [#red]-> B : five\nA[#red]-->>B : six\nA <[#red]-> B : seven\nA o<[#red]- B : eight\nA x[#red]-> B : nine\nA -[#red]x B : ten')
    expect(s.messages).toEqual(['A > B: one', 'B > A: two', 'B > A: three', 'B > A: four', 'A > B: five', 'A > B: six', 'A > B: seven', 'B > A: eight', 'A > B: nine', 'A > B: ten'])
    expect(s.arrows).toEqual(['plain filled', 'plain filled', 'dashed open', 'plain filled', 'plain filled', 'dashed open', 'plain both filled', 'plain filled', 'plain filled', 'plain cross'])
    expect(s.note).toBeUndefined()
    expect(sequence('A <[#red]- B : x').messages).toEqual(['B > A: x'])
  })

  test('is also that of a message from or to the outside', () => {
    const s = sequence('A -> B : one\n[<[#red]- A : two\nB <[#red]-] : three')
    expect(s.messages).toEqual(['A > B: one'])
    expect(s.note).toBe('Not drawn: line 3 “[<[#red]- A : two”; Not drawn: line 4 “B <[#red]-] : three”')
  })

  test('is no component: `[Web]-> B` links one', () => {
    expect(links('[Web]-> B\n[bold]-> C : x\nB --> [hidden]')).toEqual(['Web > B', 'bold > C', 'B > hidden'])
    expect(links('[Web]-[#red]-> B\nB <-[dashed]- [Web]')).toEqual(['Web > B', 'B > Web'])
  })

  test('`[dashed]` and `[dotted]` draw a dashed line', () => {
    const s = sequence('autoactivate on\nA -> B : ask\nB -[#red,dashed]> A : found\nA -[dotted]> B : more\nA -[bold]> B : ask')
    expect(s.arrows).toEqual(['plain filled', 'dashed filled', 'dashed filled', 'plain filled'])
    // (`autoactivate on`: such a line is that of an answer)
    expect(s.events.map((e) => e.t === 'msg' && [!!e.activate, !!e.deactivate])).toEqual([[true, false], [false, true], [false, true], [true, false]])
  })

  test('the color of a life line may stand right behind its sign', () => {
    const s = sequence('A -> B++#gold : one\nB -> C --++ #005500 : two\nC -> C ++#gold : three\nA -> D **#red : four')
    expect(s.messages).toEqual(['A > B: one', 'B > C: two', 'C > C: three', 'A > D: four'])
    expect(s.events.map((e) => e.t === 'msg' && [!!e.activate, !!e.deactivate])).toEqual([[true, false], [true, true], [true, false], [false, false]])
  })
})

describe('PlantUML sequence: `[hidden]` messages', () => {
  const shown = 'autonumber\nA -> B : one\nA -[#red]-> B ++ : two\nB -> A : three'

  test('are not drawn, and keep their room, their number and their life lines', () => {
    const s = sequence(shown.replace('#red', 'hidden'))
    expect(s.messages).toEqual(['1 A > B: one', '(2 A > B: two)', '3 B > A: three'])
    expect(texts(s.svg).filter((t) => /^(?:one|two|three|\d)$/.test(t)).sort()).toEqual(['1', '3', 'one', 'three'])
    // (the picture is as high and wide, and the next message is where it was)
    const all = sequence(shown)
    expect([s.w, s.h]).toEqual([all.w, all.h])
    expect(bars(s.svg)).toEqual(bars(all.svg))
    const line = (svg: string, text: string) => new RegExp(`<text [^>]*>${text}</text>`).exec(svg)![0]
    expect(line(s.svg, 'three')).toBe(line(all.svg, 'three'))
    expect(s.svg.match(/<polygon/g)?.length).toBe(all.svg.match(/<polygon/g)!.length - 1)
  })

  test('to oneself and to the outside too', () => {
    const s = sequence('autonumber\nA -> A : one\nA <[hidden]- A : two\n[-[hidden]-> A : three\nA -> A : four')
    expect(s.messages).toEqual(['1 A > A: one', '(2 A > A: two)', '4 A > A: four'])
    expect(texts(s.svg)).not.toContain('two')
    expect(s.note).toBeUndefined()
  })

  test('a note beside one and its answer are drawn', () => {
    const s = sequence('A -> B : one\nA -[hidden]> B ++ : two\nnote right : beside\nreturn three')
    expect(s.messages).toEqual(['A > B: one', '(A > B: two)', 'B > A: three'])
    expect(texts(s.svg)).toContain('beside')
    expect(texts(s.svg)).toContain('three')
  })

  test('are messages: the diagram is one of them', () => {
    expect(sequence('A -> B : one\nB -[hidden]-> C').participants).toEqual(['A', 'B', 'C'])
    expect(sequence('autoactivate on\nA -[hidden]-> B\nA -> B : two').events.map((e) => e.t === 'msg' && !!e.activate)).toEqual([true, true])
    // (in a diagram of boxes they are links)
    expect(links('[A] -[hidden]-> [B]\n[B] -> C : one')).toHaveLength(2)
  })
})

describe('PlantUML sequence: names', () => {
  test('`create X` leaves X the long name it has', () => {
    // https://plantuml.com/sequence-diagram, "Participant creation"
    const s = sequence('participant "cell: Cell" as cell <<domain>>\nA -> B : one\ncreate cell\nB -> cell : make\ncreate "The queue" as Q\nB -> Q : make')
    expect(s.participants).toEqual(['cell = «domain»\ncell: Cell', 'A', 'B', 'Q = The queue'])
    // (and it stands at the message that creates it)
    expect(s.events.map((e) => e.t === 'msg' && !!e.creates)).toEqual([false, true, true])
  })

  test('one that is declared again keeps its name, its kind and its color, and goes to the end of the row', () => {
    const row = (source: string) => {
      const [m] = parsePlantUml(uml(source))
      return m.t === 'sequence' ? m.seq.participants.map((p) => [p.id, p.label, p.kind, p.fill, p.box]) : []
    }
    // (a name of its own comes too late where a message has one already)
    expect(row('actor "The user" as U #red\nU -> B : one\nparticipant "Other" as U <<new>> #gold\nactor "Service" as B\nB -> U : two')).toEqual([
      ['U', 'The user', 'actor', 'red', undefined],
      ['B', 'B', 'participant', undefined, undefined],
    ])
    // (and into the box that is open there, or out of its own)
    const boxes = 'box "one"\nparticipant A\nparticipant B\nend box\nbox "two"\nparticipant C\ndatabase A\nend box\nparticipant B\nA -> B : x'
    expect(row(boxes).map((p) => [p[0], p[2], p[4]])).toEqual([
      ['C', 'participant', 1],
      ['A', 'participant', 1],
      ['B', 'participant', undefined],
    ])
    // (so `create participant X` begins nothing where X is there, and `create X` does)
    const made = (how: string) => sequence(`participant "Long" as X\nA -> B : one\n${how}\nB -> X : make`).events.map((e) => e.t === 'msg' && !!e.creates)
    for (const again of ['create participant X', 'create X <<new>>', 'create X order 5']) expect([again, made(again)]).toEqual([again, [false, false]])
    for (const create of ['create X', 'create X #gold', 'create "X"']) expect([create, made(create)]).toEqual([create, [false, true]])
  })

  test('`create X` and `A -> X **` tell the same, and neither line is named', () => {
    const s = sequence('A -> B : one\ncreate C\nB -> C ** : make\nC -> A : done')
    expect(s.events.map((e) => e.t === 'msg' && !!e.creates)).toEqual([false, true, false])
    expect(s.note).toBeUndefined()
    // (one that no message creates is named)
    expect(sequence('A -> B : one\ncreate C\nC -> A : done').note).toBe('Not drawn: line 3 “create C”')
    // (a message that is not drawn puts nobody in the row at the top)
    const t = sequence('A -> B : one\nA -[hidden]> C\ncreate C\nB -> C : make')
    expect(t.events.map((e) => e.t === 'msg' && !!e.creates)).toEqual([false, false, true])
    expect(t.note).toBeUndefined()
  })

  test('a name may hold `@`, and its long form may stand behind `as`', () => {
    const s = sequence('ops@host -> B as "The B" : one\nB -> Größe@x as "The\\nsize" : two\n"Other" as B -> ops@host : three')
    expect(s.messages).toEqual(['ops@host > B: one', 'B > Größe@x: two', 'B > ops@host: three'])
    // (one that is there keeps its long name)
    expect(s.participants).toEqual(['ops@host', 'B = The B', 'Größe@x = The\nsize'])
    // (in every other line too)
    const t = sequence('entity db@host\nops@host -> db@host : f(x)\ndb@host++ #gold\nnote over db@host : n\ndb@host--')
    expect(t.participants).toEqual(['db@host', 'ops@host'])
    expect(t.events.map((e) => e.t)).toEqual(['msg', 'act', 'note', 'act'])
    expect(t.note).toBeUndefined()
  })

  test('one in quotes is a text, whatever signs it holds', () => {
    const s = sequence('"Resource Owner" o-> "Bearer\\n**Filter**" : one\n"f ->(3) g" -> "a [#red]- (4)<b" ++#gold : two\nnote over "Bearer\\n**Filter**" : n')
    expect(s.messages).toEqual(['Resource Owner > Bearer\\n**Filter**: one', 'f ->(3) g > a [#red]- (4)<b: two'])
    expect(s.participants).toEqual(['Resource Owner', 'Bearer\\n**Filter** = Bearer\nFilter', 'f ->(3) g', 'a [#red]- (4)<b'])
    expect(texts(s.svg)).toContain('Filter')
  })

  test('a type in one is no tag', () => {
    const s = sequence('"List<Employee>" -> ":Map<K, List<V>>" : one\nactivate ":Map<K, List<V>>"\nreturn two\n"<<web>>\\n<b>Shop</b>" -> "vector<int>\\nof sizes" : three')
    expect(s.participants).toEqual(['List<Employee>', ':Map<K, List<V>>', '<<web>>\\n<b>Shop</b> = «web»\nShop', 'vector<int>\\nof sizes = vector<int>\nof sizes'])
    expect(texts(s.svg)).toContain('List&lt;Employee&gt;')
  })
})

describe('PlantUML sequence: what else stands at an arrow', () => {
  test('`A -> A --++` ends the life line that runs, then begins the next one', () => {
    const s = sequence('A -> A ++ : one\nA -> A --++ : two\nA -> A : three\nA -> A -- : four')
    const [one, two, ...more] = bars(s.svg)
    expect(more).toEqual([])
    expect(two[0]).toBeGreaterThanOrEqual(one[1])
    expect(two[1]).toBeGreaterThan(two[0] + 40)
  })

  test('a cross or a circle may be a capital letter, and is a name where none follows', () => {
    const s = sequence('A -X B : one\nA X<- B : two\nA ->O B : three\nA->x : four\nx --> A ++ : five\nA ->X ++ : six')
    expect(s.messages).toEqual(['A > B: one', 'B > A: two', 'A > B: three', 'A > x: four', 'x > A: five', 'A > X: six'])
    expect(s.arrows).toEqual(['plain cross', 'plain cross', 'plain filled', 'plain filled', 'dashed filled', 'plain filled'])
    expect(s.note).toBeUndefined()
    expect(sequence('A->x : one').participants).toEqual(['A', 'x'])
  })

  test('a slant needs no space', () => {
    // https://plantuml.com/sequence-diagram, "Slanted or odd arrows"
    const s = sequence('A ->(30)B : one\nA (30)<- B : two\nA(10)<--B : three\nA -[#red]>(40) B : four\nA ->(50)"The B" : five')
    expect(s.messages).toEqual(['A > B: one', 'B > A: two', 'B > A: three', 'A > B: four', 'A > The B: five'])
    // (a use case may be called 30)
    expect(links('User ->(30) : x\nUser --> (31)')).toEqual(['User > 30', 'User > 31'])
  })
})

describe('PlantUML sequence: numbers and references', () => {
  test('`autonumber` counts up the last number of any start', () => {
    // https://plantuml.com/sequence-diagram, "Message sequence numbering"
    const numbers = (start: string, more = '') => sequence(`autonumber ${start}\nA -> B\nB -> A${more}`).messages.map((m) => m.split(' ')[0])
    expect(numbers('1-1:1')).toEqual(['1-1:1', '1-1:2'])
    expect(numbers('1.1:9', '\nautonumber inc A\nA -> B')).toEqual(['1.1:9', '1.1:10', '2.1:1'])
    expect(numbers('3/4 2')).toEqual(['3/4', '3/6'])
    expect(numbers('1.1.1')).toEqual(['1.1.1', '1.1.2'])
    for (const odd of ['1-', 'x1', '1-a', '1 1:2']) expect(sequence(`autonumber ${odd}\nA -> B`).note).toBe(`Not drawn: line 2 “autonumber ${odd}”`)
  })

  test('`end` alone ends a `ref over`, and what follows is drawn', () => {
    // https://plantuml.com/sequence-diagram, "Reference over participant"
    for (const end of ['end', 'end ref', 'endref']) {
      const s = sequence(`A -> B : one\nref over A, B\nsee there\n${end}\nalt yes\nB -> A : two\nend`)
      expect(s.messages).toEqual(['A > B: one', 'B > A: two'])
      expect(texts(s.svg)).toContain('see there')
      expect(s.note).toBeUndefined()
    }
    // (what it says tells nothing of the diagram around it)
    for (const text of ['start\n:do it;', 'state Open', 'class A']) expect(sequence(`A -> B : one\nref over A\n${text}\nend\nB -> A : two`).messages).toEqual(['A > B: one', 'B > A: two'])
    // (a note may have a line `end`)
    expect(texts(sequence('A -> B : one\nnote left\nthe\nend\nend note').svg)).toEqual(expect.arrayContaining(['the', 'end']))
  })
})

describe('PlantUML sequence: texts of strangers', () => {
  test('stay texts', () => {
    const { svg } = sequence('"<script>alert(1)</script>" -> B ++#gold : <script>x</script>\n"<img src=x onerror=y>\\n&lt;b&gt;" <[#red]- B : <img src=x onerror=y>\nA as "<script>\\n</script>" -> B\nautonumber 1<2>3\nA -> B : x\nref over A\n<script>\nend')
    expect(svg).not.toMatch(/<script|<img|<b>/)
    expect(texts(svg)).toContain('1&lt;2&gt;3')
  })

  test('long lines take no time', () => {
    const t0 = performance.now()
    for (const line of ['A <[#a]-', '[#a]-', 'A as ', '"', '"A" as "B" ', '(1)<', '->(1)', 'A(1)', ' #a', '++#a', '[', '-[', 'a@', 'A -[hidden'])
      for (const tail of ['', ' B : x', '- B', '\n']) expect(() => renderDiagrams('plantuml', uml(`A -> B : x\n${line.repeat(3900 / line.length)}${tail}`))).not.toThrow()
    expect(performance.now() - t0).toBeLessThan(3000)
  })
})
