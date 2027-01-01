/** Labels of mind maps that go over several lines are one node (#1668) */
import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { renderTree, type TreeNode } from '../src/core/diagram/charts'
import { parseMermaid } from '../src/core/diagram/mermaid'
import { parsePlantUml } from '../src/core/diagram/plantuml'

/** `root{a:rect{b}, c}`, with `/` for a new line in a label */
const show = (n: TreeNode): string => `${n.label.replace(/\n/g, '/')}${n.shape ? `:${n.shape}` : ''}${n.children.length ? `{${n.children.map(show).join(', ')}}` : ''}`
const mind = (body: string) => {
  const m = parseMermaid(`mindmap\n${body}`)
  if (m.t !== 'tree') throw new Error(m.t)
  return show(m.root)
}
const note = (body: string) => renderDiagrams('mermaid', `mindmap\n${body}`)[0].note

describe('Mermaid mind map: a label over several lines', () => {
  test('in quotes, with backticks or without, is one node', () => {
    expect(mind('  root["`**Summer trip**\ntwo weeks in July\nby train`"]\n    Mountains\n    Lake')).toBe('Summer trip/two weeks in July/by train:rect{Mountains, Lake}')
    expect(mind('  root\n    a["one\n  two\n\n      three"]\n      b\n    c')).toBe('root{one/two//three:rect{b}, c}')
    // (bold over the end of a line)
    expect(mind('  root["`**one\n two** three`"]')).toBe('one/two three:rect')
    expect(note('  root["`**Summer trip**\ntwo weeks`"]\n    Lake')).toBeUndefined()
  })

  test('in every shape, with an id before it or none', () => {
    for (const [open, close, shape] of [
      ['(', ')', 'round'],
      ['[', ']', 'rect'],
      ['((', '))', 'circle'],
      ['))', '((', 'cloud'],
      [')', '(', 'cloud'],
      ['{{', '}}', 'hexagon'],
    ]) {
      const one = `one/two:${shape}{b}`
      for (const id of ['a', 'Größe-1.b', 'my node', '']) expect(mind(`  root\n    ${id}${open}"one\n two"${close}\n      b\n    c`)).toBe(`root{${one}, c}`)
      expect(mind(`  root\n    a${open}one<br/>two${close}\n      b\n    c`)).toBe(`root{${one}, c}`)
      expect(mind(`  root\n    a${open}\n      one\n      two\n    ${close}\n      b\n    c`)).toBe(`root{${one}, c}`)
      expect(mind(`  root\n    a${open} "one\n two"\n    ${close}\n      b\n    c`)).toBe(`root{${one}, c}`)
      expect(mind(`  root\n    a${open}"one\n [2]"\n    ${close}\n      b`)).toBe(`root{one/[2]:${shape}{b}}`)
      expect(mind(`  root\n    a${open}one${close}:::hot\n    c`)).toBe(`root{one:${shape}, c}`)
    }
    expect(mind('  root\n    a[`**one**\n two`]')).toBe('root{one/two:rect}')
  })

  test('bold and italic are marks in every label, with backticks or without', () => {
    expect(mind('  root\n    a["**b** and *i*"]\n    c(**d** e)\n    f **g**\n    h[5 * 3 * 2]\n    i[a_long_name and _u_]')).toBe('root{b and i:rect, d e:round, f g, 5 * 3 * 2:rect, a_long_name and u:rect}')
  })

  test('brackets in the text of quotes are text', () => {
    expect(mind('  root["a [b] (c)"]\n    x["`(y)\n z] {{w}}`"]\n    z["one ) two"]')).toBe('a [b] (c):rect{(y)/z] {{w}}:rect, one ) two:rect}')
    expect(mind('  root["`(one\n b["x"]')).toBe('root["`(one{x:rect}')
  })

  test('a class, an icon or a comment after it; tabs; Windows line ends', () => {
    expect(mind('  root\n    a["one\n two"]:::hot\n    ::icon(mdi mdi-fire)\n      b\n    c["x\n y"] %% note\n    d(d) %% note\n    :::cold big\n    e')).toBe('root{one/two:rect{b}, x/y:rect, d:round, e}')
    expect(mind('\troot\n\t\ta["one\n\t\ttwo"]\n\t\t\tb\n\t\tc')).toBe('root{one/two:rect{b}, c}')
    expect(mind('  root\n\ta["one\n two"]\n        b\n    c')).toBe('root{one/two:rect{b}, c}')
    expect(mind('  root\r\n    a["`one\r\n two`"]\r\n      b\r\n    c')).toBe('root{one/two:rect{b}, c}')
  })

  test('a label that nothing closes takes no other node with it, and is named', () => {
    expect(mind('  root\n    a["never\n    b\n    c')).toBe('root{a["never, b, c}')
    expect(note('  root\n    a["never\n    b\n    c')).toBe('Never closed: line 3 “a["never”')
    expect(mind('  root\n    a["never\n    b["yes"]\n    c')).toBe('root{a["never, yes:rect, c}')
    expect(mind('  root\n    a["`never\n    b\n    c["`x`"]\n    d')).toBe('root{a["`never, b, x:rect, d}')
    expect(mind('  root\n    a[never\n    b[yes]\n    c((no\n    d')).toBe('root{a[never, yes:rect, c((no, d}')
    expect(note('  root\n    a[never\n    b[yes]\n    c((no\n    d')).toBe('Never closed: line 3 “a[never”; Never closed: line 5 “c((no”')
    expect(mind('  root["never')).toBe('root["never')
  })

  test('a bracket in a plain text begins no label', () => {
    for (const texts of [
      ['1) Budget', '2) Time (h)', '3) End'],
      ['Smile :(', 'b', 'c d (e)'],
      ['Phone (home)', 'f(x) = y', 'a["x"] and more', 'my box[text]'],
      ['well (see', 'the notes) there', 'x'],
    ]) {
      const body = `  root\n${texts.map((t) => `    ${t}`).join('\n')}`
      expect(mind(body)).toBe(`root{${texts.join(', ')}}`)
      expect(note(body)).toBeUndefined()
    }
  })

  test('brackets with nothing in them, and round ones after several words, are text', () => {
    expect(mind('  root\n    foo.bar()\n    main()\n    g(x)\n    ()\n    Größe(y)')).toBe('root{foo.bar(), main(), x:round, :round, y:round}')
    expect(mind('  root\n    ok :)\n    sad :(\n    more :)\n    x')).toBe('root{ok :), sad :(, more :), x}')
    expect(mind('  root\n    Costs (see\n    below)\n    x')).toBe('root{Costs (see, below), x}')
    expect(mind('  root\n    my box[one\n    two]\n    x')).toBe('root{one/two:rect, x}')
  })

  test('underscores inside a word stay, and each letter in marks loses its own', () => {
    expect(mind('  root\n    a__b__c\n    a__b__\n    __all__ of it\n    f[_x_, _y_ and *z*]')).toBe('root{a__b__c, a__b__, all of it, x, y and z:rect}')
  })

  test('thousands of labels that nothing closes are read at once', () => {
    const at = performance.now()
    for (const open of ['a["', 'a["`', 'a[', 'a((', 'a)', 'a["x"'])
      expect(mind(`root\n${` ${open}\n b\n`.repeat(20_000)}`).length).toBeGreaterThan(100_000)
    // (one of them before a hundred thousand lines)
    expect(mind(`root\n a["\n${' b\n'.repeat(100_000)}`).length).toBeGreaterThan(100_000)
    expect(performance.now() - at).toBeLessThan(4000)
  })
})

describe('mind maps: nodes of many lines', () => {
  type Box = { x: number; y: number; w: number; h: number; kind: string }
  const drawn = (root: TreeNode) => {
    const { svg } = renderTree(root)
    const boxes: Box[] = []
    for (const m of svg.slice(svg.indexOf('/>')).matchAll(/<rect x="([\d.]+)" y="([\d.]+)" width="([\d.]+)" height="([\d.]+)" rx="([\d.]+)"|<circle cx="([\d.]+)" cy="([\d.]+)" r="([\d.]+)"|<polygon points="([^"]+)"/g))
      if (m[1]) boxes.push({ x: +m[1], y: +m[2], w: +m[3], h: +m[4], kind: m[5] })
      else if (m[6]) boxes.push({ x: +m[6] - +m[8], y: +m[7] - +m[8], w: 2 * +m[8], h: 2 * +m[8], kind: 'circle' })
      else {
        const p = m[9].split(' ').map((q) => q.split(',').map(Number))
        boxes.push({ x: p[5][0], y: p[0][1], w: p[2][0] - p[5][0], h: p[3][1] - p[0][1], kind: 'hexagon' })
      }
    return { svg, boxes }
  }
  const many = (n: number) => Array.from({ length: n }, (_, k) => `line ${k} of these`).join('\n')

  test('a circle, a hexagon and a cloud hold their first and last line', () => {
    for (const n of [1, 2, 3, 5, 9]) {
      const [circle, hexagon, cloud] = (['circle', 'hexagon', 'cloud'] as const).map((shape) => drawn({ label: many(n), shape, children: [] }).boxes[0])
      const text = drawn({ label: many(n), shape: 'rect', children: [] }).boxes[0]
      const half = (text.w - 24) / 2
      /** how far from the middle the first line begins */
      const top = (text.h - 14) / 2 - 3
      expect(Math.hypot(half, top)).toBeLessThan(circle.w / 2)
      expect(half + (hexagon.h / 4) * (top / (hexagon.h / 2))).toBeLessThan(hexagon.w / 2)
      const r = Number(cloud.kind)
      const into = Math.max(0, r - (cloud.h / 2 - top))
      expect(half).toBeLessThan(cloud.w / 2 - r + Math.sqrt(r * r - into * into))
    }
  })

  test('no node stands on another, however many lines it has', () => {
    let seed = 7
    const next = (n: number) => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) >> 8) % n
    const node = (depth: number): TreeNode => ({ label: many(next(3) ? 1 : 1 + next(9)), shape: (['rect', 'round', 'circle', 'cloud', 'hexagon'] as const)[next(5)], children: depth < 4 ? Array.from({ length: next(4) }, () => node(depth + 1)) : [] })
    let seen = 0
    for (let k = 0; k < 400; k++) {
      const { boxes } = drawn(node(0))
      seen += boxes.length
      boxes.forEach((a, i) => {
        for (const b of boxes.slice(i + 1)) if (a.x < b.x + b.w - 0.1 && b.x < a.x + a.w - 0.1 && a.y < b.y + b.h - 0.1 && b.y < a.y + a.h - 0.1) throw new Error(`${JSON.stringify(a)} on ${JSON.stringify(b)}`)
      })
    }
    expect(seen).toBeGreaterThan(2000)
  })
})

describe('PlantUML mind map: `:` … `;` over several lines', () => {
  const uml = (body: string) => {
    const src = `@startmindmap\n${body}\n@endmindmap`
    const [m] = parsePlantUml(src)
    if (m.t !== 'tree') throw new Error(m.t)
    return [show(m.root), renderDiagrams('plantuml', src)[0].note]
  }

  test('ends at the `;`, also before a stereotype', () => {
    expect(uml('* a\n** :b\nc;\n** d')).toEqual(['a{b/c, d}', undefined])
    expect(uml('* a\n** :b\nc; <<green>>\n*** e\n** d')).toEqual(['a{b/c «green»{e}, d}', undefined])
    expect(uml('* a\n** :b; <<green>>\n** d')).toEqual(['a{b «green», d}', undefined])
    expect(uml('* a\n** :b;\n** d')).toEqual(['a{b, d}', undefined])
  })

  test('one that nothing ends is named, and the nodes below it are nodes', () => {
    expect(uml('* a\n** :b\n** d\n*** e')).toEqual(['a{b, d{e}}', 'Never closed: line 3 “** :b”'])
    expect(uml('* a\n** :b\nc\n** d')).toEqual(['a{b, d}', 'Never closed: line 3 “** :b”; Not drawn: line 4 “c”'])
  })
})

test('a label of thousands of lines, each with signs that open a bold text and none that closes it', () => {
  const at = performance.now()
  const lines = 'x-__a\n'.repeat(80_000)
  const m = parseMermaid(`mindmap\n  root["${lines}"]`)
  if (m.t !== 'tree') throw new Error(m.t)
  expect(m.root.label.startsWith('x-__a\nx-__a')).toBe(true)
  expect(performance.now() - at).toBeLessThan(2000)
  // one that closes before them is read
  const two = parseMermaid('mindmap\n  root["__a\nb__ c __d"]')
  expect(two.t === 'tree' && two.root.label).toBe('a\nb c __d')
})
