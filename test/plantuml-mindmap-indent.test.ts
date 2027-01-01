/** A PlantUML mind map written as a Markdown list: one sign, and the levels by the spaces or tabs before it */
import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import type { TreeNode } from '../src/core/diagram/charts'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const show = (n: TreeNode): string => `${n.label.replace(/\n/g, '/')}${n.children.length ? `{${n.children.map(show).join(', ')}}` : ''}`
const tree = (body: string, kind = 'mindmap') => {
  const [m] = parsePlantUml(`@start${kind}\n${body}\n@end${kind}`)
  if (m.t !== 'tree') throw new Error(m.t)
  return show(m.root)
}

describe('a PlantUML mind map with one sign at each line', () => {
  // (each as PlantUML 1.2026.10 draws it)
  test.each([
    ['* root\n\t* a\n\t\t* a1\n\t\t* a2\n\t* b', 'root{a{a1, a2}, b}'],
    ['* root\n  * a\n    * a1\n  * b', 'root{a{a1}, b}'],
    ['# root\n  # a\n    # a1', 'root{a{a1}}'],
    // the whole of it indented
    ['  * root\n    * a\n      * a1\n    * b', 'root{a{a1}, b}'],
    // several signs say the level, wherever they stand; one under them by its indent
    ['* root\n ** a\n  *** a1\n ** b', 'root{a{a1}, b}'],
    ['* root\n** a\n  * b', 'root{a{b}}'],
    ['  * root\n  ** a\n   * b', 'root{a, b}'],
    // the spaces behind a comment count
    ["* root\n  * a\n/' c '/    * a1\n  * b", 'root{a{a1}, b}'],
    // no box, a color
    ['* root\n  *_ a\n    *[#red] a1', 'root{a{a1}}'],
  ])('%j', (body, want) => {
    expect(tree(body)).toBe(want)
  })

  test('a work breakdown, which PlantUML takes with a tab for each level', () => {
    expect(tree('* root\n\t* a\n\t\t* a1\n\t\t* a2\n\t* b', 'wbs')).toBe('root{a{a1, a2}, b}')
    expect(tree('- root\n\t- a\n\t\t- a1', 'wbs')).toBe('root{a{a1}}')
  })

  // PlantUML draws none of these: as near to what is meant as can be
  test('with levels of two and four spaces, and after a label over several lines', () => {
    expect(tree('* root\n    * a\n      * a1\n    * b')).toBe('root{a{a1}, b}')
    expect(tree('    * root\n      * a\n  * b\n    * b1')).toBe('root{a, b{b1}}')
    expect(tree('* root\n  * :two\nlines;\n    * c\n  * d')).toBe('root{two/lines{c}, d}')
  })

  test('without indents nothing changes: all hang under the first', () => {
    expect(tree('* root\n* a\n* b')).toBe('root{a, b}')
    expect(tree('+ root\n++ a\n-- b\n--- b1')).toBe('root{a, b{b1}}')
  })

  test('in the picture the second level stands right of the first', () => {
    const { svg } = renderDiagrams('plantuml', '@startmindmap\n* root\n  * first\n    * second\n@endmindmap')[0]
    const x = (word: string) => Number(new RegExp(`<text[^>]* x="([\\d.]+)"[^>]*>(?:<tspan[^>]*>)?${word}`).exec(svg)?.[1])
    expect(x('second')).toBeGreaterThan(x('first') + 20)
  })
})
