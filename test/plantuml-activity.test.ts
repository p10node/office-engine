import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const uml = (s: string) => `@startuml\n${s}\n@enduml`

/** the texts of the one drawing of `source`, in the order they are drawn, and its note */
function drawn(source: string) {
  const [r, ...more] = renderDiagrams('plantuml', uml(source))
  expect(more).toEqual([])
  const texts = [...r.svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1].replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'))
  return { texts, note: r.note, svg: r.svg }
}

/** the labels of the steps and conditions of an activity diagram, the links between them, the colours given to them, and the note */
function steps(source: string) {
  const { note } = drawn(source)
  const [m] = parsePlantUml(uml(source))
  if (m.t !== 'graph') throw new Error(`expected a graph, got ${m.t}`)
  const { nodes, clusters, edges } = m.graph
  const name = new Map(nodes.map((n) => [n.id, n.label || n.shape]))
  return {
    labels: nodes.filter((n) => n.label).map((n) => n.label),
    links: edges.map((e) => `${name.get(e.from)} > ${name.get(e.to)}${e.label ? ` (${e.label})` : ''}`),
    grounds: Object.fromEntries([...nodes, ...clusters].filter((n) => n.label && n.style?.fill).map((n) => [n.label, n.style!.fill])),
    boxes: clusters.map((c) => c.label),
    note,
  }
}

describe('PlantUML activity: what stands behind a step is not its text', () => {
  test('the colour of an action', () => {
    // https://plantuml.com/activity-diagram-beta, "Colors"
    const s = steps('start\n:starting progress;\n:reading configuration files\nThese files should be edited at this point!; <<#HotPink>>\n:ending of the process; <<#AAAAAA>>')
    expect(s.labels).toEqual(['starting progress', 'reading configuration files\nThese files should be edited at this point!', 'ending of the process'])
    expect(s.grounds).toEqual({ 'reading configuration files\nThese files should be edited at this point!': '#ff69b4', 'ending of the process': '#aaaaaa' })
    // (of a gradient the first, as at an element; where there is none of that name, as without one)
    expect(steps(':a; <<#blue\\green>>\n:b; <<#nocolor>>\n:c; <<#F00;line:blue>>\n:d; <<##red>>').grounds).toEqual({ a: '#0000ff', c: '#f00' })
  })

  test('the shape of an action', () => {
    // https://plantuml.com/activity-diagram-beta, "SDL using Stereotypes"
    const s = steps(':Ready;\n:next(o); <<procedure>>\nsplit\n :nak(i); <<input>>\nsplit again\n :next(o)\n on several lines; <<procedure>>\n :i := i + 1; <<task>>\nsplit again\n :i > 5; <<continuous>>\nstop\nend split\n:finish;')
    expect(s.labels).toEqual(['Ready', 'next(o)', 'nak(i)', 'next(o)\non several lines', 'i := i + 1', 'i > 5', 'finish'])
    expect(s.note).toBeUndefined()
  })

  test('several of them, and an address', () => {
    expect(steps(':a; <<#pink>> <<input>>\n:b;<<FontColor:red;BackGroundColor:blue;>>\n:c; [[http://example.org/c]]\n:d; <<save>> [[http://example.org/d{see} d]]').labels).toEqual(['a', 'b', 'c', 'd'])
    // (what stands before the `;` is text)
    expect(steps(':a; b <<c>>;\n:see [[http://example.org/d the site]]; <<input>>\n:<<d>> e;').labels).toEqual(['a; b «c»', 'see [[http://example.org/d the site]]', '«d» e'])
  })

  test('of the first step of a loop and of the one on its way back', () => {
    const s = steps('repeat :read; <<#pink>>\n:use;\nbackward :warn\nthe user; <<#palegreen>>\nrepeat while (more?) is (yes) not (no) <<#lightblue>>\nstop')
    expect(s.labels).toEqual(['read', 'use', 'warn\nthe user', 'more?'])
    expect(s.links).toEqual(['read > use', 'use > more?', 'more? > warn\nthe user (yes)', 'warn\nthe user > read', 'more? > end (no)'])
    expect(s.grounds).toEqual({ read: '#ffc0cb', 'warn\nthe user': '#98fb98', 'more?': '#add8e6' })
  })

  test('a note keeps what its lines say', () => {
    const d = drawn('start\n:a;\nnote right\n:b; <<input>>\n#red:c; [[http://example.org]]\nif (d) then (e) <<#pink>>\nend note\n:f;')
    expect(d.texts).toEqual(['a', ':b; «input»', '#red:c; [[http://example.org]]', 'if (d) then (e) «#pink»', 'f'])
    // (a line that begins as an action does not go on over the end of the note)
    const s = steps('start\n:a;\nnote right\n:b and\nc\nend note\n:d;')
    expect(s.labels).toEqual(['a', ':b and\nc', 'd'])
    expect(s.note).toBeUndefined()
  })

  test('of a condition', () => {
    const s = steps('start <<#red>>\nif (a?) then (yes) <<#pink>>\n:b;\nelseif (c?) is (ok) then <<#palegreen>>\n:d;\nelse (no)\n:e;\nendif <<x>>\nwhile (f?) is (yes) <<#pink>>\n:g;\nendwhile (no)\nswitch (h?) <<#pink>>\ncase (1)\n:i;\ncase (2)\n:j;\nendswitch\nstop <<x>>')
    expect(s.note).toBeUndefined()
    expect(s.labels).toEqual(['a?', 'b', 'c?', 'd', 'e', 'f?', 'g', 'h?', 'i', 'j'])
    expect(s.links).toEqual(steps('start\nif (a?) then (yes)\n:b;\nelseif (c?) is (ok) then\n:d;\nelse (no)\n:e;\nendif\nwhile (f?) is (yes)\n:g;\nendwhile (no)\nswitch (h?)\ncase (1)\n:i;\ncase (2)\n:j;\nendswitch\nstop').links)
    expect(s.grounds).toEqual({ 'a?': '#ffc0cb', 'c?': '#98fb98', 'f?': '#ffc0cb', 'h?': '#ffc0cb' })
  })
})

describe('PlantUML activity: a colour before a statement', () => {
  test('a condition or a loop with one is none of the actions', () => {
    const colored = steps('#red:if (a?) then (yes)\n:b;\n#blue/white:elseif (c?) then (ok)\n:d;\nelse (no)\n:e;\nendif\n#red:while (f?)\n:g;\nendwhile\n#red:repeat :h;\n:i;\nrepeat while (j?)\n#red:switch (k?)\ncase (1)\n:l;\nendswitch')
    const plain = steps('if (a?) then (yes)\n:b;\nelseif (c?) then (ok)\n:d;\nelse (no)\n:e;\nendif\nwhile (f?)\n:g;\nendwhile\nrepeat :h;\n:i;\nrepeat while (j?)\nswitch (k?)\ncase (1)\n:l;\nendswitch')
    expect(colored.note).toBeUndefined()
    expect(colored).toEqual(plain)
    // with a `;` at its end, or not to its end a condition, it is an action
    expect(steps(':a;\n#red:if (possible);\n#red:if (possible) read\nthe rest;\n#red/blue:b;').labels).toEqual(['a', 'if (possible)', 'if (possible) read\nthe rest', 'b'])
  })

  test('the name of a partition is what follows it', () => {
    // https://plantuml.com/activity-diagram-beta, "Grouping or partition"
    const s = steps('start\npartition #lightGreen "Input Interface" {\n:read config file;\n}\npartition #red/white testPartition {\n:b;\n}\ngroup "Back" #pink {\n:c;\n}\npartition #gold {\n:d;\n}\ncard E #cyan <<x>> {\n:e;\n}\ngroup #1 priority {\n:f;\n}\nstop')
    expect(s.boxes).toEqual(['Input Interface', 'testPartition', 'Back', '', 'E', '#1 priority'])
    expect(s.grounds).toEqual({ 'Input Interface': '#90ee90', testPartition: '#ff0000', Back: '#ffc0cb', E: '#00ffff' })
    expect(s.note).toBeUndefined()
  })
})

describe('PlantUML activity: an action of several lines', () => {
  test('goes on after a line that ends with a tag, a bracket, a slash or a row of a table', () => {
    expect(steps('start\n:read <b>name</b>\nand <b>address</b>\nof the customer;\nstop').labels).toEqual(['read name\nand address\nof the customer'])
    expect(steps(':POST /orders/{id}\nwith the address, see [3]\nin /var/log/\n//or there//\nand x >\ny; <<#pink>>\n:next;').labels).toEqual(['POST /orders/{id}\nwith the address, see [3]\nin /var/log/\nor there\nand x >\ny', 'next'])
    expect(steps(':table\n|= a |= b |\n| 1 | 2 |;\n|Lane|\n:next;').labels).toEqual(['table\n|= a |= b |\n| 1 | 2 |', 'next'])
    // (a word of the syntax at the beginning of a text)
    expect(steps(':wait <i>x</i>\nif possible\nend of the line;\n:next;').labels).toEqual(['wait x\nif possible\nend of the line', 'next'])
  })

  test('as the documentation writes one', () => {
    // https://plantuml.com/creole, "Horizontal lines"
    const d = drawn('start\n:You can have horizontal line\n----\nOr dotted title\n//and title... //\n==Title==\nOr double-line title\n--Another title--\nOr single-line title\nEnjoy!;\nstop')
    expect(d.note).toBeUndefined()
    expect(d.texts).toEqual(expect.arrayContaining(['and title... ', 'Or double-line title', 'Or single-line title', 'Enjoy!']))
  })

  test('the signs of a shape end one where a statement follows', () => {
    const next = [':b;', '#red:b;', 'if (b) then (yes)\n:c;\nendif', 'while (b)\n:c;\nendwhile', 'repeat :b;\nrepeat while (c)', '-> text;\n:b;', '-[#blue]-> text\non two lines;\n:b;', '|Lane|\n:b;', 'note right: b;', 'note right\nb;\nend note', 'stop', 'stop;', 'kill', 'fork\n:b;\nend fork', 'fork\n:b|\nend fork {or}\n:c;', 'split\n:b;\nend split', 'label b;', 'goto b;', 'partition b {\n:c;\n}', '(B)']
    for (const sign of ['|', '<', '>', '/', ']', '}'])
      for (const n of next) {
        const s = steps(`start\n:a\nlong ${sign}\n${n}`)
        expect(s.labels[0]).toBe('a\nlong')
        expect(s.note).toBeUndefined()
        expect(s.labels.slice(1)).toEqual(steps(`start\n${n}`).labels)
      }
    // in a container, and as the last line there is
    expect(steps('partition p {\n:a|\n}\n:b>').labels).toEqual(['a', 'b'])
    // the end of a tag or a link is none of them
    expect(steps(':read <b>name</b>\n:see [[http://example.org]]\n:now //here//\nstop').labels).toEqual(['read name', 'see [[http://example.org]]', 'now here'])
  })

  test('a `}` closes a brace of the text before it closes a partition', () => {
    const json = 'Send\n{\n"user": {\n"ids": [1, 2]\n}\n}'
    const s = steps(`start\npartition p {\n:${json};\n:b]\n}\n:c;`)
    expect(s.labels).toEqual([json, 'b', 'c'])
    expect(s.note).toBeUndefined()
    // (one that is closed on its own line opens none)
    expect(steps('partition p {\n:GET /orders/{id} |\n}\n:b;').labels).toEqual(['GET /orders/{id}', 'b'])
  })

  test('the limits stay', () => {
    const long = (n: number, end: string) => `start\n:${Array(n).fill(`${'x'.repeat(98)} `).join('\n')}${end}\n:next;`
    expect(steps(long(39, ';')).labels).toHaveLength(2)
    expect(() => steps(long(50, ';'))).toThrow('a line is too long to read')
    // what has ended before is an action, whatever follows
    expect(steps(`:a]\n${'x\n'.repeat(3000)}y;\n:b;`).labels).toEqual(['a', 'b'])
    const line = (s: string) => s.repeat(Math.ceil(3900 / s.length)).slice(0, 3900)
    for (const s of [' ', ';', '; ', '; <<', ';<<a>>', '<<a>>', ')', ') ', 'then', '[[', ';[[a', ';[[]]', '#red:', '|', '<', '>', '(', '{', ' #a'])
      for (const begin of [':', 'if (', 'if (a) ', 'start', '#red:if (', '#red:repeat', 'repeat :', 'partition ', 'partition #red ', '|']) {
        const t = performance.now()
        try {
          drawn(`start\n${Array(8).fill(`${begin}${line(s)}x\n${begin}${line(s)}>>`).join('\n')}\n:a;`)
        } catch (e) {
          expect(String(e)).toContain('too long to read')
        }
        expect(performance.now() - t).toBeLessThan(3000)
      }
  })

  test('what a stranger writes there stays text', () => {
    for (const e of ['<script>alert(1)</script>', '<img onerror=alert(1) src=x>', '&lt;script&gt;', '"><script>x</script>'])
      for (const src of [`:a ${e}\n${e};`, `:a; <<${e}>>`, `:a; <<#red"${e}>>`, `:a; <<#red>> <<${e}>>`, `partition #red"${e} "${e.replace(/"/g, '')}" {\n:a;\n}`, `partition ${e} #red${e} {\n:a;\n}`, `if (${e}) then (${e}) <<#${e}>>\n:a;\nendif`]) {
        const { svg } = drawn(`start\n${src}\nstop`)
        expect(svg).not.toMatch(/<(?!\/?(?:svg|desc|rect|text|path|line|circle|ellipse|polygon|polyline)\b)/)
        expect(svg.replace(/>[^<]*</g, '><')).not.toMatch(/on(?:error|load)|script/)
      }
  })
})
