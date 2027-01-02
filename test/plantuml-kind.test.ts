/** PlantUML names no kind of diagram in the text: which it is, is told from the lines (#1663) */
import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import type { Model } from '../src/core/diagram/model'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const puml = (body: string): Model => parsePlantUml(`@startuml\n${body}\n@enduml`)[0]
const sequence = (body: string) => {
  const m = puml(body)
  if (m.t !== 'sequence') throw new Error(`${JSON.stringify(body)} is a ${m.left?.what}`)
  return m.seq
}
const messages = (body: string) => sequence(body).events.flatMap((e) => (e.t === 'msg' ? [e] : []))

// samples of the documentation of PlantUML, and the like with brackets and names that mislead
const KINDS: Record<string, string[]> = {
  'PlantUML sequence diagram': [
    'Ann -> Bob : see [1]',
    'actor Ann #red;line:blue\nAnn -> Bob : see [1]',
    'Ann -> Bob : x\nnote left #red;line:blue : hello',
    // (a line that is of no diagram, beside a slant and marks of time)
    'A ->(10) B : x\nsome text',
    '{s} A -> B : x\nsome text',
    '& A -> B : x\nsome text',
    'Ann -> Bob',
    'Ann -[#0000FF]-> Bob : ok',
    'Ann -[#red]> Bob : ok',
    'Ann ->x Bob : ok',
    'Ann ->o Bob : ok',
    'Ann -\\ Bob : ok',
    'Bob \\\\- Ann',
    'Bob //-- Ann',
    'Bob o\\\\-- Ann',
    'Bob <-> Ann',
    'Bob <->o Ann',
    'Bob ->> Ann',
    'a x-> b',
    'a o->o b : x',
    'a x<->x b',
    'a -//o b',
    'a -/ b : t',
    'a <- b : t (x)',
    'x -> x : t',
    'o -> x : t',
    '[-> A : DoWork\nA -> A : Internal (call)\nA ->] : << req >>\nA<--] : done\n[<- A : Done',
    '?-> A : x\nA -> B\nA ->? : y [z]',
    'A -> B : ok (1)\n[x<- B\nB ->o]\nB x<-]',
    'alice -> bob ++ : hello(x)\nbob -> bib ++ #005500 : hello\nbob -> george ** : create\nreturn done\nbob -> george !! : delete\nreturn success',
    'alice -> bob --++ #gold: hello',
    'A ->(10) B : t',
    'A (10)<- B : t',
    'A ->(40) B++: Rq\nB -->(20) A--: Rs',
    '{start} A -> B : start (x)\n{end} B -> A : f\n{start} <-> {end} : some time (long)',
    'A -> B : hello\n& B -> C : hi (there)',
    'Alice -> "Bob()" : Hello\n"Bob()" -> "This is very\\nlong" as Long\nLong --> "Bob()" : ok',
    'A -> B : x\nnote left\nsee (1) and [2]\nclass X\nend note',
    'A -> B : x\nnote right: this (is) a note',
    'A -> B\nnote over A, B : n [x]',
    'A -> B\nhnote over A\nidle (now)\nendhnote',
    'A -> B : q\n...\nB --> A : r\n...5 minutes (or so) later...\nB --> A : bye',
    'A -> B : q\ngroup My label [My label 2]\nA -> C : x\nend',
    'A -> B\nopt cache (warm)\nB -> C\nend',
    '== Init ==\nA -> B : x',
    'A -> B : x\nref over B : see (y)',
    'box "Internal (x)" #LightBlue\nparticipant Bob\nend box\nBob -> C',
    'Bob -> Alice : hello\ncreate Other\nAlice -> Other : new(1)\ncreate control String\nAlice -> String\nnote right : You can also (put) notes!\nAlice --> Bob : ok',
    'database -> server : read(x)\nserver --> node : see [1]',
    'Database --> Server : 3 orders',
    'actor A\ndatabase D\nA -> D : read(x)\nD --> A : [rows]',
    'loop -> end : x (y)',
    'State -> B : x',
    'A -> B : see [*]',
    'A -> B : a || b',
    'Max -> Max : x',
    'class -> interface : x',
    'autonumber "<b>[000]"\nA -> B : x',
    'alt#Gold #LightBlue Successful case (x)\nA->B: x\nelse #Pink Failure\nA->B: y\nend',
    'actor Bob #red\nparticipant "I have a (long) name" as L\nBob->L: Log',
    'A ---> B : long',
    'hide footbox\nA -> B : x(y)',
    'hide unlinked\nA -> B',
    'A -x B : lost',
    'A -> B : f(x)\n[-> A : g(x)',
    'A -> B : f(x)\nnote left\nclass X\nend note\nnote right\n[a] --> [b]\nend note',
    'A --> B\ncreate C\nsomething (new)',
    ...['A <<x>>', 'A order 2', 'A #red', 'A as "a (b)"', '"a (b)" as A'].map((d) => `actor ${d}\nnode -> A : f(x)`),
    'Participant A\nACTOR "B (b)" as B #red\nA -> B : f(x)\nNote over A : x (y)\nActivate B\nEnd',
    'participant "A (x)" as A <<(C,#ADD1B2) Test>> order 2\nactor B as "b (c)"\nA -> B : [x]',
    'A -> B : f(x)\ndestroy B\ndeactivate A\nB++ #red\nB--',
    'A -> B : f(x)\n& note right: x\nnote across: all (of them)\nnote top: x (y)\n/ rnote over B\n(x)\nendrnote',
    'par\nA -> B : f(x)\nalso\nA -> C : g(x)\nend\nbreak (x)\ncritical [x]\npartition (x)\nelse\nend\nbox "A (x)"\nend box',
    'A -> B : f(x)\nB++ #red\nB--',
    // (a message may be hidden; `-[norank]->` is of links alone)
    'A --> B : f(x)\nA -[hidden]-> C',
    'A -> B : f(x)\ndestroy B',
    'A -> B : f(x)\n... (later) ...\n|||\n||45||\n...',
    'A -> B : f(x)\nskinparam componentStyle rectangle\n!pragma teoz true',
    // a note that is never closed is closed by the end of the next one, as PlantUML has it
    'A -> B : f(x)\nnote left\nclass X\nnote right\n[a] --> [b]\nend note\nB -> A : g(x)',
  ],
  'PlantUML diagram': [
    '[First] --> [Second] : uses (v2)',
    '(Use case) <- :Actor:',
    'Ann -> (Buy)',
    'database DB\n[Web] --> DB',
    'node N\nA --> N',
    'class A\nA --> B : has',
    'A --> B\nA : int x',
    'A --> B : has\nA : foo()',
    'A --> B : has\nA : int x',
    'A --> B\nB -- C',
    'A --> B : x\nB -- C',
    'A -- B : x',
    'A ..> B : uses',
    'A --> B : x\nnote "x" as N',
    'A -down-> B : x\nB --> C : y',
    'A "1" --> "many" B : x',
    'Class01 <|-- Class02\nClass03 *-- Class04\nClass05 o-- Class06\nClass07 .. Class08\nClass09 -- Class10',
    'Class11 <|.. Class12\nClass13 --> Class14\nClass15 ..> Class16\nClass17 ..|> Class18\nClass19 <--* Class20',
    'Class21 #-- Class22\nClass23 x-- Class24\nClass25 }-- Class26\nClass27 +-- Class28\nClass29 ^-- Class30',
    'left to right direction\nA --> B\nB --> C',
    'hide empty members\nA --> B',
    'A --> B\nnote "x" as N\nN .. A',
    'stack S\nS --> B',
    '"Name" as x\nx --> y',
    'actor User\n(Login) as UC\nUser -> UC : t',
    ':Main Admin: as Admin\n(Use the application) as (Use)\nUser -> (Start)\nUser --> (Use)\nAdmin ---> (Use) : This is\\nanother label',
    'User -> (Start)\nnote right of (Use)\nA note can also\nbe on several lines\nend note',
    'actor A\ndatabase D\nqueue Q\ncloud K\nA --> D\nD --> Q\nQ --> K',
    'package "Some Group" {\nHTTP - [First Component]\n[Another Component]\n}\n[Another Component] --> [Folder 3]',
    'DataAccess - [First Component]\n[First Component] ..> HTTP : use',
    'interface "Data Access" as DA\nDA - [First Component]',
    '[Web] --> Database : x\nDatabase --> [API]',
    'node node1\nnode node2\nnode1 -- node2 : label1\nnode1 .. node2\nnode1 ~~ node2\nnode1 == node2',
    'artifact a\nfoo1 -[bold]-> a',
    'agent a\na -> b : x(y)',
    'object user\nuser : name = "Dummy"\nuser : id = 123',
    'object o1\nobject o2\no1 --> o2 : x',
    'map CC {\n UK => London\n}',
    'class Foo {\n a -> b\n + run(x) : y\n}',
    'Foo --> Bar : <<use>>\nBar : run()',
    'entity A {\n * id : int\n}\nentity B {\n}\nA ||--o{ B',
    'A }|..|{ B',
    'skinparam componentStyle uml2\n[A] -> [B] : x',
    '() "x" as I\nI --> [C]',
    'component c [\nlong (text)\n]\nc --> d',
    'A --> B\nnote top of A : x',
    'A -[hidden]- B',
    'abstract class X\nX <|-- Y',
    'Foo::bar --> Baz::qux : l',
    'actor U\nU -> [x-ray] : t',
    '[x-ray] --> A : t',
    'A -> [B]',
    'together {\nclass A\n}\nA --> B',
    // a line that is of no sequence diagram: what the brackets say holds
    ...['stack', 'label', 'circle', 'action', 'process', 'port', 'portin', 'portout', 'diamond', 'exception', 'record', 'dataclass', 'metaclass', 'stereotype', 'static class', '<>', 'something new'].map((k) => `${k} A\nA --> B : f(x)`),
    ...['Class', 'Component', 'Node', 'Interface', 'Cloud', 'Rectangle'].map((k) => `${k} Foo\nFoo --> B : [x]`),
    'Package P {\n}\nA --> B : f(x)',
    'partition P {\nA -> B : f(x)',
    'note left : x',
    'A -> B : f(x)\nnote left\nx\nend note\nnote right\nclass X',
    'yaml D {\na: 1\n}\nA --> B : f(x)',
    'A --> B : f(x)\nnote on link : why',
    'A --> B : f(x)\nnote left on link\nwhy\nend note',
    'A --> B : f(x)\nnote top of A : x',
    'A --> B : f(x)\nnote bottom of A\nx\nend note',
    'A --> B : f(x)\nA --( C',
    'A --> B : f(x)\nA )-- C',
    'A --> B : f(x)\nA --@ C',
    'A --> B : x\nA --( C',
    'A::m --> C\nA --> C : f(x)',
    'A --> B : f(x)\nA --> C #red;line.dashed : g',
    'A --> B : x\nA --> C #line:red',
    'A --> B : f(x)\nA -[thickness=2]-> C',
    'A --> B : f(x)\nA -[norank]-> C',
    'database D {\n}\nA --> D : f(x)',
    'left to right direction\nactor A\nA --> U : x',
  ],
  'PlantUML state diagram': [
    '[*] --> State1\nState1 --> [*]\nState1 : this is a string\nState1 -> State2',
    'state "Long (name)" as L\nL --> M : go [x]',
    'state A {\n X --> Y\n}\nA --> B : f(x)',
    'state c <<choice>>\nA --> c',
  ],
  'PlantUML activity diagram': [
    'start\n:Hello (world);\nstop',
    ':Hello;\n:World;',
    'if (x) then (yes)\n:a;\nelse (no)\n:b;\nendif',
    'start\nrepeat\n:a -> b;\nrepeat while (more?)\nstop',
    'start\nfork\n:a;\nfork again\n:b;\nend fork\nstop',
    'start\n:a;\nnote right\nA -> B : x\nend note\nstop',
    '|Lane|\nstart\n:x;\nstop',
  ],
}

describe('the kind of a PlantUML text', () => {
  for (const [kind, samples] of Object.entries(KINDS)) {
    test(kind, () => {
      for (const s of samples) expect([s, puml(s).left?.what]).toEqual([s, kind])
    })
  }

  test('messages with brackets and without participant lines are drawn in their order', () => {
    const got = messages('Browser -> Server : login(user, password)\nServer -> Database : find user\nDatabase --> Server : user record\nServer --> Browser : token (valid 1 hour)')
    expect(got.map((e) => [e.from, e.to, e.text, e.dashed])).toEqual([
      ['Browser', 'Server', 'login(user, password)', false],
      ['Server', 'Database', 'find user', false],
      ['Database', 'Server', 'user record', true],
      ['Server', 'Browser', 'token (valid 1 hour)', true],
    ])
  })

  // (the text of the message alone would make a state diagram of it)
  for (const line of ['create Carl', 'autonumber', 'autonumber 10 5', 'return ok', 'ref over A, B : see there', '== Later ==', '...', '...5 minutes later...', '|||', '||45||'])
    test(`${line}: a line of sequence diagrams`, () => {
      expect(puml(`A -> B : see [*]\n${line}`).left?.what).toBe('PlantUML sequence diagram')
    })

  test('a link of something called Database is a link in a component diagram', () => {
    const m = puml('[Web] --> Database : x\nDatabase --> [API]\ndatabase "The data" as D')
    if (m.t !== 'graph') throw new Error(m.t)
    expect(m.graph.edges.map((e) => [e.from, e.to])).toEqual([['Web', 'Database'], ['Database', 'API']])
    expect(m.graph.nodes.map((n) => [n.label, n.shape])).toEqual([['Web', 'component'], ['Database', 'rect'], ['API', 'component'], ['The data', 'cylinder']])
  })
})

test('`hide footbox`: no boxes at the bottom', () => {
  expect([sequence('A -> B : x').footer, sequence('hide footbox\nA -> B : x').footer, sequence('A -> B : x\nHide Footbox').footer]).toEqual([undefined, false, false])
})

test('a word for the kind of a participant in capitals is that word', () => {
  expect(sequence('Actor A\nCREATE Database B\nA -> B : x').participants.map((p) => [p.id, p.kind])).toEqual([['A', 'actor'], ['B', 'database']])
})

test('a note before the first message, beside nobody, is named', () => {
  for (const note of ['note right : see spec', 'note left\nsee spec\nend note', 'note across : see spec']) {
    const [head] = note.split('\n')
    expect([note, renderDiagrams('plantuml', `@startuml\n${note}\nA -> B : f(x)\n@enduml`).map((d) => d.note ?? '').join('|').includes(head)]).toEqual([note, true])
    expect([note, sequence(`participant A\n${note}\nA -> B : f(x)`).events.map((e) => e.t)]).toEqual([note, ['note', 'msg']])
  }
})

test('a message to or from outside the diagram is named, and a line that is of no sequence diagram', () => {
  const note = (body: string) => renderDiagrams('plantuml', `@startuml\n${body}\n@enduml`)[0].note
  expect(note('[-> A : f(x)\nA -> B : ok\nB ->] : g\n?-> A')).toBe('Not drawn: line 2 “[-> A : f(x)”; Not drawn: line 4 “B ->] : g”; Not drawn: line 5 “?-> A”')
  expect(note('participant A\nA -> B : ok\nsomething')).toBe('Not drawn: line 4 “something”')
})

describe('the arrows of PlantUML messages', () => {
  test('each is read: who sends, whether the line is dashed, and its head', () => {
    const arrows: [string, string, string, boolean, string][] = [
      ['->', 'a', 'b', false, 'filled'],
      ['-->', 'a', 'b', true, 'filled'],
      ['--->', 'a', 'b', true, 'filled'],
      ['->>', 'a', 'b', false, 'open'],
      ['-->>', 'a', 'b', true, 'open'],
      ['-\\', 'a', 'b', false, 'half'],
      ['-\\\\', 'a', 'b', false, 'half'],
      ['-/', 'a', 'b', false, 'half'],
      ['--//', 'a', 'b', true, 'half'],
      ['\\\\-', 'b', 'a', false, 'half'],
      ['//--', 'b', 'a', true, 'half'],
      ['->x', 'a', 'b', false, 'cross'],
      ['-x', 'a', 'b', false, 'cross'],
      ['->o', 'a', 'b', false, 'filled'],
      ['->>o', 'a', 'b', false, 'open'],
      ['-\\o', 'a', 'b', false, 'half'],
      ['x->', 'a', 'b', false, 'filled'],
      ['o->o', 'a', 'b', false, 'filled'],
      ['o\\\\--', 'b', 'a', true, 'half'],
      ['<-', 'b', 'a', false, 'filled'],
      ['<--', 'b', 'a', true, 'filled'],
      ['x<-', 'b', 'a', false, 'cross'],
      ['<->', 'a', 'b', false, 'filled'],
      ['o<->o', 'a', 'b', false, 'filled'],
      ['-[#red]>', 'a', 'b', false, 'filled'],
      ['-[#0000FF]->', 'a', 'b', true, 'filled'],
      ['<-[#red]-', 'b', 'a', true, 'filled'],
      ['->(10)', 'a', 'b', false, 'filled'],
      ['(10)<-', 'b', 'a', false, 'filled'],
    ]
    for (const [arrow, from, to, dashed, head] of arrows) {
      for (const text of ['', ' : see (1)']) {
        const got = messages(`a ${arrow} b${text}`)
        expect([arrow, ...got.map((e) => [e.from, e.to, e.dashed, e.head, e.text])]).toEqual([arrow, [from, to, dashed, head, text.slice(3)]] as never)
      }
    }
  })

  test('a participant called x or o, or whose name ends with an x, has no cross', () => {
    expect(messages('x -> x : a\no -> x : b\nMax -> Max : c').map((e) => [e.from, e.to, e.head])).toEqual([['x', 'x', 'filled'], ['o', 'x', 'filled'], ['Max', 'Max', 'filled']])
  })

  test('participants called as a word of the language send and receive', () => {
    const s = sequence('database -> server : a\nloop -> end : b\nend -> note : c\nnote --> database : d')
    expect(s.participants.map((p) => p.id)).toEqual(['database', 'server', 'loop', 'end', 'note'])
    expect(s.events.map((e) => e.t)).toEqual(['msg', 'msg', 'msg', 'msg'])
  })

  test('a name given in a message is that of the participant', () => {
    expect(sequence('"Bob()" -> "A long name" as L : x\nL --> "Bob()"').participants.map((p) => [p.id, p.label])).toEqual([['Bob()', 'Bob()'], ['L', 'A long name']])
  })

  test('participants stand in the order they are written, whoever sends', () => {
    expect(sequence('A <- B : x\nC <-- A').participants.map((p) => p.id)).toEqual(['A', 'B', 'C'])
  })
})
