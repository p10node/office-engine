/** Static members of a class are underlined, abstract ones in italics (#1766) */
import { describe, expect, test } from 'bun:test'
import { renderDiagrams, type DiagramLang } from '../src/core/diagram'

/** the texts of the picture that are no headings, each with how it is written */
const members = (lang: DiagramLang, src: string) =>
  [...renderDiagrams(lang, src)[0].svg.matchAll(/<text([^>]*)>([^<]*)<\/text>/g)]
    .filter(([, attrs]) => !attrs.includes('font-weight'))
    .map(([, attrs, text]) => `${attrs.includes('text-decoration="underline"') ? '_' : ''}${attrs.includes('font-style="italic"') ? '/' : ''}${text.replace(/&lt;/g, '<').replace(/&gt;/g, '>')}`)
const mermaid = (...lines: string[]) => members('mermaid', `classDiagram\nclass A {\n${lines.join('\n')}\n}`)
const plantuml = (...lines: string[]) => members('plantuml', `@startuml\nclass A {\n${lines.join('\n')}\n}\n@enduml`)

describe('Mermaid', () => {
  test('`$` and `*` right after the brackets of a method, or at its end', () => {
    expect(mermaid('+count()$ int', '+find(id)* Item', '+save(item) bool')).toEqual(['_+count() int', '/+find(id) Item', '+save(item) bool'])
    expect(mermaid('+count() int$', '+find() Item*', 'a()$', 'b()*')).toEqual(['_+count() int', '/+find() Item', '_a()', '/b()'])
  })

  test('at the end of an attribute', () => {
    expect(mermaid('+int total$', 'String name*', '-int age')).toEqual(['_+int total', '/String name', '-int age'])
  })

  test('with generics, on the line of the class, and on one of its own', () => {
    expect(mermaid('+all()$ List~int~', '+all() List~int~$', '+List~int~ items$')).toEqual(['_+List<int> items', '_+all() List<int>', '_+all() List<int>'])
    expect(members('mermaid', 'classDiagram\nclass A { +one()$ }\nA : +two()* int\nA : three$')).toEqual(['_three', '_+one()', '/+two() int'])
  })

  test('a sign that is of a type or a name stays', () => {
    expect(mermaid('-int* p', '+cost$ x', '+copy(char* a, $b) int* p', '+run(p*)$ int')).toEqual(['-int* p', '+cost$ x', '+copy(char* a, $b) int* p', '_+run(p*) int'])
  })
})

test('PlantUML: {static}, {classifier} and {abstract}', () => {
  expect(plantuml('{static} String id', '{abstract} void run()', '+ {static} total : int', '{classifier} of(x)', '{method} plain', 'last() {abstract}', '{Static} b', '{ABSTRACT} c')).toEqual(['_String id', '/void run()', '_+ total : int', '_of(x)', 'plain', '/last()', '_b', '/c'])
  // under a title, and on a line of its own
  expect(plantuml('a', '-- more --', '{static} b')).toEqual(['a', 'more', '_b'])
  expect(members('plantuml', '@startuml\nclass A\nA : {static} count() : int\nA : {abstract} x\n@enduml')).toEqual(['/x', '_count() : int'])
})
