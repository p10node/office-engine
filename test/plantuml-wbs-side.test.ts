/** `<` and `>` after the stars of a PlantUML work breakdown say a side, and are no text (#1769) */
import { expect, test } from 'bun:test'
import type { TreeNode } from '../src/core/diagram/charts'
import { parsePlantUml } from '../src/core/diagram/plantuml'

const labels = (kind: 'wbs' | 'mindmap', body: string) => {
  const m = parsePlantUml(`@start${kind}\n${body}\n@end${kind}`)[0]
  if (m.t !== 'tree') throw new Error(m.t)
  const of = (n: TreeNode): string[] => [(n.shape === 'none' ? '_' : '') + n.label.trim(), ...n.children.flatMap(of)]
  return of(m.root)
}

test('the sign is left out of the text, in every form of a line', () => {
  expect(labels('wbs', '* Project\n** Plan\n***< Budget\n***> Team\n****< Tools')).toEqual(['Project', 'Plan', 'Budget', 'Team', 'Tools'])
  expect(labels('wbs', '+ New Job\n++ Decide\n+++> Gaps\n++-< List')).toEqual(['New Job', 'Decide', 'Gaps', 'List'])
  expect(labels('wbs', '* A\n**_< b\n**<_ c\n**_ d')).toEqual(['A', '_b', '_c', '_d'])
  expect(labels('wbs', '* A\n**<[#pink] b\n**>:c\nd;\n**<(x1) e\n**< "f" as x2')).toEqual(['A', 'b', 'c\nd', 'e', 'f'])
})

test('a `<` or `>` of the text stays', () => {
  expect(labels('wbs', '* A\n** 1 < 2\n** < 3\n**< > 4\n** <&flag> flag\n**<b>bold</b>')).toEqual(['A', '1 < 2', '< 3', '> 4', 'flag', 'bold'])
  expect(labels('mindmap', '* A\n**< b')).toEqual(['A', '< b'])
})
