/** Participants that begin at a message and end at one: `create` and `destroy` in sequence diagrams (#1765) */
import { describe, expect, test } from 'bun:test'
import { renderDiagrams, type DiagramLang } from '../src/core/diagram'
import { parseMermaid } from '../src/core/diagram/mermaid'
import type { Model } from '../src/core/diagram/model'
import { parsePlantUml } from '../src/core/diagram/plantuml'
import { textWidth } from '../src/core/diagram/svg'

const events = (m: Model) => {
  if (m.t !== 'sequence') throw new Error(m.t)
  return m.seq.events.map((e) => (e.t === 'msg' ? `${e.from}>${e.to}${e.creates ? ' creates' : ''}` : e.t === 'destroy' ? `destroy ${e.who}` : e.t))
}
const mermaid = (body: string) => events(parseMermaid(`sequenceDiagram\n${body}`))
const plantuml = (body: string) => events(parsePlantUml(`@startuml\n${body}\n@enduml`)[0])
const draw = (lang: DiagramLang, body: string) => renderDiagrams(lang, lang === 'mermaid' ? `sequenceDiagram\n${body}` : `@startuml\n${body}\n@enduml`)[0]

interface Box { x: number; y: number; w: number; h: number }
const boxes = (svg: string): Box[] => [...svg.matchAll(/<rect x="([\d.]+)" y="([\d.]+)" width="([\d.]+)" height="([\d.]+)" rx="3"/g)].map(([, x, y, w, h]) => ({ x: +x, y: +y, w: +w, h: +h }))
/** the first box of each participant, from left to right */
const heads = (svg: string) => boxes(svg).filter((b, _, all) => all.every((o) => o.x !== b.x || o.y >= b.y)).sort((a, b) => a.x - b.x)
/** the lines of the participants: from where to where */
const lives = (svg: string) => [...svg.matchAll(/<line x1="([\d.]+)" y1="([\d.]+)" x2="\1" y2="([\d.]+)"[^>]*stroke-dasharray="5 4"/g)].map(([, x, y0, y1]) => ({ x: +x, y0: +y0, y1: +y1 }))
const crosses = (svg: string) => [...svg.matchAll(/<line x1="([\d.]+)" y1="([\d.]+)" x2="[\d.]+" y2="([\d.]+)" fill="none" stroke="#c0392b"/g)].filter((_, k) => !(k % 2)).map(([, x, y0, y1]) => ({ x: +x + 8, y: (+y0 + +y1) / 2 }))
const arrows = (svg: string) => [...svg.matchAll(/<line x1="([\d.]+)" y1="([\d.]+)" x2="([\d.]+)" y2="\2" fill="none" stroke="#4b5563"/g)].map(([, x1, y, x2]) => ({ x1: +x1, y: +y, x2: +x2 }))
const bars = (svg: string) => [...svg.matchAll(/<rect x="([\d.]+)" y="([\d.]+)" width="10" height="([\d.]+)" fill="#f3f4f6"/g)].map(([, x, y, h]) => ({ x: +x + 5, y0: +y, y1: +y + +h }))

const JOB = 'App->>Server: open page\ncreate participant Printer\nServer->>Printer: print page\ndestroy Printer\nPrinter-->>Server: done\nServer->>App: page printed'

describe('Mermaid', () => {
  test('`create` is of the message after it, `destroy` too: its end is after that message', () => {
    expect(mermaid(JOB)).toEqual(['App>Server', 'Server>Printer creates', 'Printer>Server', 'destroy Printer', 'Server>App'])
    // the destroyed one may be at either end
    expect(mermaid('A->>B: x\ndestroy B\nA-xB: end')).toEqual(['A>B', 'A>B', 'destroy B'])
  })

  test('the box stands at its message, its line begins there and ends at the X', () => {
    const { svg, note } = draw('mermaid', JOB)
    expect(note).toBeUndefined()
    const [app, server, printer] = heads(svg)
    expect(app.y).toBe(server.y)
    const [, print, done] = arrows(svg)
    expect(printer.y + printer.h / 2).toBe(print.y)
    // the arrow ends at the side of the box
    expect(print.x2).toBe(printer.x)
    const life = lives(svg).find((l) => Math.abs(l.x - printer.x - printer.w / 2) < 0.02)!
    expect(life.y0).toBe(printer.y + printer.h)
    const [x] = crosses(svg)
    expect(life.y1).toBe(x.y)
    expect(x.x).toBeCloseTo(life.x, 1)
    expect(x.y).toBeGreaterThan(done.y)
    // the two that are left stand at the bottom again, the printer does not
    expect(boxes(svg)).toHaveLength(5)
  })

  test('an actor with a name, notes, blocks, numbers and activations between them', () => {
    const body = 'autonumber\nparticipant A\ncreate actor C as Carl the<br/>third\nalt found\nNote over A: wait\nA->>+C: Hi\nelse none\ncreate participant D\nC->>D: Hi\nend\ndestroy C\nloop twice\nA->>C: bye\nend'
    expect(mermaid(body)).toEqual(['block', 'note', 'A>C creates', 'else', 'C>D creates', 'end', 'block', 'A>C', 'destroy C', 'end'])
    const { svg, note } = draw('mermaid', body)
    expect(note).toBeUndefined()
    const [, c] = lives(svg)
    // what is active is so from the box on, and not after the end
    expect(bars(svg)).toEqual([{ x: c.x, y0: c.y0, y1: c.y1 }])
  })

  test('activated before its message: from its box on', () => {
    const { svg } = draw('mermaid', 'create participant B\nactivate B\nA->>B: x\nB->>A: y\ndeactivate B')
    expect(bars(svg)[0].y0).toBe(lives(svg)[0].y0)
  })

  test('a high box has the room it needs above and below, and its side of a long text', () => {
    const { svg } = draw('mermaid', 'A->>B: first\ncreate participant C as one<br/>two<br/>three<br/>four<br/>five\nB->>C: a text that is much longer than the way to the box\nA->>B: next')
    const [first, make, next] = arrows(svg)
    const [a, b, c] = heads(svg)
    expect(c.y).toBeGreaterThan(first.y)
    expect(c.y + c.h).toBeLessThan(next.y - 17)
    expect(make.x2 - make.x1).toBeGreaterThan(textWidth('a text that is much longer than the way to the box', 13) + 29)
    // the row at the top is as high as those in it
    expect([a.y, b.y, lives(svg)[0].y0]).toEqual([16, 16, a.y + a.h])
  })

  test('a high one that has ended takes no room at the bottom', () => {
    const { svg, h } = draw('mermaid', 'A->>B: x\ncreate participant C as one<br/>two<br/>three<br/>four<br/>five\nB->>C: y\ndestroy C\nC->>A: z')
    const foot = boxes(svg).sort((p, q) => p.y - q.y).at(-1)!
    expect(h).toBe(Math.ceil(foot.y + foot.h + 16))
  })

  test('in a group of participants', () => {
    const { svg, note } = draw('mermaid', 'box Aqua Team\nparticipant A\ncreate participant B\nend\nA->>B: x')
    expect(note).toBeUndefined()
    const team = /<rect x="([\d.]+)" y="([\d.]+)" width="([\d.]+)" height="([\d.]+)" rx="2"/.exec(svg)!.slice(1).map(Number)
    const [a, b] = heads(svg)
    expect(b.y).toBeGreaterThan(a.y)
    expect(b.x > team[0] && b.x + b.w < team[0] + team[2] && b.y > team[1] && b.y + b.h < team[1] + team[3]).toBe(true)
  })

  test('a block around the message is around the box', () => {
    const { svg } = draw('mermaid', 'A->>B: x\nloop daily\ncreate participant C as A long name\nB->>C: y\nend')
    const [x, y, w, h] = /<rect x="([\d.]+)" y="([\d.]+)" width="([\d.]+)" height="([\d.]+)" fill="none"/.exec(svg)!.slice(1).map(Number)
    const c = heads(svg)[2]
    expect(c.x > x && c.x + c.w < x + w && c.y > y && c.y + c.h < y + h).toBe(true)
  })

  test('where the next message is of others Mermaid refuses the text: the line is named, the rest drawn', () => {
    expect(mermaid('A->>B: x\ncreate participant C\nA->>B: y\nA->>C: z')).toEqual(['A>B', 'A>B', 'A>C'])
    expect(draw('mermaid', 'A->>B: x\ncreate participant C\nA->>B: y\nA->>C: z').note).toBe('Not drawn: line 3 “create participant C”')
    expect(mermaid('A->>B: x\ndestroy A\nB->>C: y')).toEqual(['A>B', 'B>C'])
    expect(draw('mermaid', 'A->>B: x\ndestroy A\nB->>C: y').note).toBe('Not drawn: line 3 “destroy A”')
    // the created one sends, is there already, or no message follows
    expect(draw('mermaid', 'create participant C\nC->>A: y').note).toBe('Not drawn: line 2 “create participant C”')
    expect(draw('mermaid', 'A->>B: x\ncreate participant B as Bob\nA->>B: y').note).toBe('Not drawn: line 3 “create participant B as Bob”')
    expect(draw('mermaid', 'A->>B: x\ncreate participant B as Bob\nA->>B: y').svg).not.toContain('>Bob<')
    expect(draw('mermaid', 'A->>B: x\ncreate actor C\ndestroy A').note).toBe('Not drawn: line 3 “create actor C”; Not drawn: line 4 “destroy A”')
    // (one that creates may stand between `destroy` and its message)
    expect(mermaid('A->>B: x\ndestroy B\ncreate participant C\nA->>C: y\nB->>A: z')).toEqual(['A>B', 'A>C creates', 'B>A', 'destroy B'])
  })
})

describe('PlantUML', () => {
  test('`create X` and `create control X as Y` begin at the first message to them, `**` at its own', () => {
    expect(plantuml('Bob -> Ann : hello\ncreate Other\nAnn -> Other : new\ncreate control "A string" as S\nAnn -> S\nAnn -> Bob\nbob -> george ** : create\nbob -> george !!')).toEqual(['Bob>Ann', 'Ann>Other creates', 'Ann>S creates', 'Ann>Bob', 'bob>george creates', 'bob>george', 'destroy george'])
    const [m] = parsePlantUml('@startuml\ncreate control "A string" as S\nAnn -> S\n@enduml')
    if (m.t !== 'sequence') throw new Error(m.t)
    expect(m.seq.participants.map((p) => [p.id, p.label, p.kind])).toEqual([['S', 'A string', 'control'], ['Ann', 'Ann', 'participant']])
  })

  test('one declared before stays where it is in the row; one that has had a message is there already', () => {
    expect(plantuml('participant C\nparticipant A\nA -> C ** : x')).toEqual(['A>C creates'])
    expect(plantuml('A -> C : x\nA -> C ** : y')).toEqual(['A>C', 'A>C'])
    expect(draw('plantuml', 'A -> C : x\ncreate C\nA -> C : y').note).toBe('Not drawn: line 3 “create C”')
    expect(draw('plantuml', 'create Z\nZ -> A : y').note).toBe('Not drawn: line 2 “create Z”')
    // it has sent before it is sent to; it sends to itself; it is told twice to begin
    expect(plantuml('create Z\nZ -> A : y\nA -> Z : x')).toEqual(['Z>A', 'A>Z'])
    expect(plantuml('create Z\nZ -> Z : y')).toEqual(['Z>Z'])
    expect(draw('plantuml', 'create Z\ncreate Z\nA -> Z : x').note).toBe('Not drawn: line 2 “create Z”')
    // no message follows
    expect(draw('plantuml', 'A -> B : x\ncreate Z').note).toBe('Not drawn: line 3 “create Z”')
  })

  test('one created on the left of the one that sends: the arrow ends at the right side of its box', () => {
    const { svg } = draw('plantuml', 'participant Printer\nparticipant A\nA -> Printer ** : x')
    const [p, a] = heads(svg)
    expect(p.y).toBeGreaterThan(a.y)
    expect(arrows(svg).map((r) => r.x2)).toEqual([p.x + p.w])
  })

  test('what is destroyed is not active any more', () => {
    const { svg } = draw('plantuml', 'A -> B ++ : x\nB -> C ++ : y\ndestroy C\nB -> A : z')
    const x = crosses(svg)[0]
    expect(bars(svg).find((b) => b.x === x.x)!.y1).toBe(x.y)
  })

  test('a `return` before any message is named under the picture', () => {
    expect(draw('plantuml', 'participant A\nreturn done\nA -> B : x').note).toBe('Not drawn: line 3 “return done”')
  })
})

test('thousands of ends that wait for a message are not gone through at each message', () => {
  const text = (ends: number) => [...Array.from({ length: ends }, (_, k) => `destroy X${k}`), ...Array.from({ length: 4000 }, (_, k) => `create participant P${k}\nA->>P${k}: x`)].join('\n')
  const time = (ends: number) => {
    const from = performance.now()
    mermaid(text(ends))
    return performance.now() - from
  }
  const least = (ends: number) => Math.min(time(ends), time(ends), time(ends))
  least(500)
  expect(least(8000) / least(500)).toBeLessThan(5)
})
