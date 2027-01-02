import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const uml = (s: string) => `@startuml\n${s}\n@enduml`

/** the messages of a sequence diagram (`1 A > B: text`), how many life lines begin at whom, and the note under the drawing */
function sequence(source: string) {
  const [r, ...more] = renderDiagrams('plantuml', uml(source))
  expect(more).toEqual([])
  const [m] = parsePlantUml(uml(source))
  if (m.t !== 'sequence') throw new Error(`expected a sequence diagram, got ${m.t}`)
  const begun: Record<string, number> = {}
  for (const e of m.seq.events) {
    const who = e.t === 'msg' && e.activate ? e.to : e.t === 'act' && e.on ? e.who : undefined
    if (who) begun[who] = (begun[who] ?? 0) + 1
  }
  return {
    messages: m.seq.events.flatMap((e) => (e.t === 'msg' ? [`${e.num ? `${e.num} ` : ''}${e.from} > ${e.to}: ${e.text}`] : [])),
    begun,
    participants: m.seq.participants.map((p) => p.id),
    events: m.seq.events,
    note: r.note,
    svg: r.svg,
  }
}

/** where a text of the picture begins */
const at = (svg: string, text: string) => Number(new RegExp(`<text x="([\\d.]+)"[^>]*>${text}</text>`).exec(svg)?.[1])
/** the places of the life lines, from left to right */
const lifelines = (svg: string) => [...svg.matchAll(/<line x1="([\d.]+)"[^>]* stroke="#9aa3b2"/g)].map((m) => Number(m[1]))

describe('PlantUML sequence: `return` answers the message at which the running life line began', () => {
  test('a life line of `activate`', () => {
    // https://plantuml.com/sequence-diagram, "Return"
    expect(sequence('Bob -> Alice : hello\nactivate Alice\nAlice -> Alice : some action\nreturn bye').messages).toEqual(['Bob > Alice: hello', 'Alice > Alice: some action', 'Alice > Bob: bye'])
    // (calls in calls)
    const s = sequence('Browser -> Server : GET /orders\nactivate Server\nServer -> DB : select\nactivate DB\nDB -> Log : slow query\nreturn rows\nreturn 200 OK')
    expect(s.messages).toEqual(['Browser > Server: GET /orders', 'Server > DB: select', 'DB > Log: slow query', 'DB > Server: rows', 'Server > Browser: 200 OK'])
    expect(s.begun).toEqual({ Server: 1, DB: 1 })
  })

  test('one that `deactivate` ended is answered no more, be it named or not', () => {
    for (const end of ['deactivate C', 'deactivate', 'C--'])
      expect(sequence(`A -> B : ask\nactivate B\nB -> C : look\nactivate C\nC --> B : found\n${end}\nreturn done`).messages).toEqual(['A > B: ask', 'B > C: look', 'C > B: found', 'B > A: done'])
  })

  test('one that begins by itself is no call', () => {
    // (C has nothing to do with the last message, and after a divider or the end of a group there is none)
    for (const between of ['', '== later ==', 'alt yes\nB -> C : look\nend'])
      expect(sequence(`A -> B ++ : ask\n${between}\nactivate C\nreturn done`).messages.at(-1)).toBe('B > A: done')
    // where no message began one, the last message is answered
    expect(sequence('activate B\nA -> B : ask\nreturn done\nreturn again').messages).toEqual(['A > B: ask', 'B > A: done', 'A > B: again'])
  })

  test('`A++` and `A--`, and names in quotes', () => {
    const s = sequence('"Web shop" -> "Order service" : ask\nactivate "Order service" #gold\n"Order service" -> DB : look\nDB++ #red\nreturn rows\nreturn done')
    expect(s.messages).toEqual(['Web shop > Order service: ask', 'Order service > DB: look', 'DB > Order service: rows', 'Order service > Web shop: done'])
    expect(s.participants).toEqual(['Web shop', 'Order service', 'DB'])
    expect(s.begun).toEqual({ 'Order service': 1, DB: 1 })
    expect(s.note).toBeUndefined()
    expect(sequence('A -> B : x\ndeactivate "<script>alert(1)</script> <img src=x onerror=y> &lt;b&gt;"').svg).not.toMatch(/<script|<img|<b>/)
  })

  test('`++--` begins the one of the receiver, and ends the one of the sender', () => {
    const s = sequence('A -> B ++ : one\nB -> C ++-- : two')
    expect(s.begun).toEqual({ B: 1, C: 1 })
    expect(s.events.at(-1)).toMatchObject({ activate: true, deactivate: true })
  })

  test('the answer has the head of the call; its color is no text', () => {
    const s = sequence('A ->> B ++ : x\nreturn #blue y\nA -> B ++ : z\n& return')
    expect(s.messages).toEqual(['A > B: x', 'B > A: y', 'A > B: z', 'B > A: '])
    expect(s.events.map((e) => e.t === 'msg' && [e.head, e.dashed])).toEqual([['open', false], ['open', true], ['filled', false], ['filled', true]])
  })
})

describe('PlantUML sequence: `autoactivate on`', () => {
  test('a call begins a life line of its receiver, an answer ends one of its sender', () => {
    // https://plantuml.com/sequence-diagram, "Lifeline Activation and Destruction"
    const s = sequence('autoactivate on\nalice -> bob : hello\nbob -> bob : self call\nbill -> bob #005500 : hello from thread 2\nbob -> george ** : create\nreturn done in thread 2\nreturn rc\nbob -> george !! : delete\nreturn success')
    expect(s.messages).toEqual(['alice > bob: hello', 'bob > bob: self call', 'bill > bob: hello from thread 2', 'bob > george: create', 'bob > bill: done in thread 2', 'bob > bob: rc', 'bob > george: delete', 'bob > alice: success'])
    expect(s.begun).toEqual({ bob: 3 })
    expect(s.note).toBeUndefined()
    const ends = sequence('autoactivate on\nA -> B : x\nB ->> C : y\nC --> B : z\nB ->x D : lost\nreturn done')
    expect(ends.messages.at(-1)).toBe('B > A: done')
    expect(ends.begun).toEqual({ B: 1, C: 1 })
  })

  test('from that line on, until it is switched off', () => {
    expect(sequence('A -> B : x\nautoactivate on\nA -> C : y\nautoactivate off\nA -> D : z').begun).toEqual({ C: 1 })
  })
})

describe('PlantUML sequence: messages from and to the outside', () => {
  test('are not drawn, but have their number and their life line, and are answered', () => {
    const s = sequence('autonumber\n[-> A ++ : start\nA -> B ++ : do\nreturn ok\nA ->o] : tell\nreturn done\nB -> A : later')
    expect(s.messages).toEqual(['2 A > B: do', '3 B > A: ok', '6 B > A: later'])
    expect(s.begun).toEqual({ A: 1, B: 1 })
    expect(s.note).toBe('Not drawn: line 3 “[-> A ++ : start”; Not drawn: line 6 “A ->o] : tell”; Not drawn: line 7 “return done”')
    // (`activate` after one is of it)
    expect(sequence('A -> B : x\n?-> B : start\nactivate B\nB -> A : do\nreturn done').messages).toEqual(['A > B: x', 'B > A: do'])
  })

  test('with nothing at that end too', () => {
    const s = sequence('autonumber\n-> A ++ : start\nA -> B ++ : do\nreturn ok\nA -> : tell\nreturn done\n<-- "A" : out\nB -> A : later')
    expect(s.messages).toEqual(['2 A > B: do', '3 B > A: ok', '7 B > A: later'])
    expect(s.begun).toEqual({ A: 1, B: 1 })
    expect(s.note).toBe('Not drawn: line 3 “-> A ++ : start”; Not drawn: line 6 “A -> : tell”; Not drawn: line 7 “return done”; and 1 more')
    expect(sequence('autoactivate on\n-> A : start\nA -> B : do\nreturn ok\nreturn done').messages).toEqual(['A > B: do', 'B > A: ok'])
  })

  test('of two signs at one the first counts, and a note stands beside its participant', () => {
    expect(sequence('A -> B : x\n[-> A --++ : y').begun).toEqual({})
    const { svg } = sequence('A -> B : x\n[-> C : in\nnote right : about in\nB -> C : y')
    expect(at(svg, 'about in')).toBeGreaterThan(lifelines(svg)[2])
  })

  test('do not put a participant into the row', () => {
    expect(sequence('autoactivate on\n[-> C : start\nA -> B : x').participants).toEqual(['A', 'B'])
    expect(() => sequence('[-> A ++ : start\nnote right : why\ndeactivate')).toThrow('cannot read “[-> A ++ : start”')
  })
})

describe('PlantUML sequence: numbers and notes', () => {
  test('`autonumber inc` begins the levels after it again', () => {
    // https://plantuml.com/sequence-diagram, "Message sequence numbering"
    const s = sequence('autonumber 1.1.1\nA -> B\nB --> A\nautonumber inc A\nA -> B\nB --> A\nautonumber inc B\nA -> B\nB --> A\nautonumber inc A\nA -> B\nautonumber inc B\nB --> A')
    expect(s.messages.map((m) => m.split(' ')[0])).toEqual(['1.1.1', '1.1.2', '2.1.1', '2.1.2', '2.2.1', '2.2.2', '3.1.1', '3.2.1'])
  })

  test('without a letter it counts up the last but one', () => {
    expect(sequence('autonumber 1.1.1\nA -> B\nB --> A\nautonumber inc\nA -> B').messages.at(-1)).toBe('1.2.1 A > B: ')
    expect(sequence('autonumber 5\nA -> B\nautonumber inc\nA -> B').messages.at(-1)).toBe('7 A > B: ')
  })

  test('a note beside a message is on its side of it, whichever way the message goes', () => {
    // https://plantuml.com/sequence-diagram, "Notes on messages"
    const { svg } = sequence('Alice->Bob : hello\nnote left: first\nBob->Alice : ok\nnote right: second\nnote left: third\nend note')
    const [alice, bob] = lifelines(svg)
    expect(at(svg, 'first')).toBeLessThan(alice)
    expect(at(svg, 'second')).toBeGreaterThan(bob)
    expect(at(svg, 'third')).toBeLessThan(alice)
    // (the answer of `return` too)
    const answer = sequence('A -> B ++ : ask\nreturn done\nnote right\nsecond\nend note').svg
    expect(at(answer, 'second')).toBeGreaterThan(lifelines(answer)[1])
  })
})
