import { describe, expect, test } from 'bun:test'
import * as diagram from '../packages/diagram/src/index'
import * as graphviz from '../packages/graphviz/src/index'
import * as markdown from '../packages/markdown/src/index'
import * as mermaid from '../packages/mermaid/src/index'
import * as plantuml from '../packages/plantuml/src/index'

const noSvg = (html: string) => html.replace(/<svg[\s\S]*?<\/svg>/g, '<svg/>')

describe('diagram packages', () => {
  test('render: an SVG and its size', () => {
    for (const d of [mermaid.render('graph LR\n  A --> B'), plantuml.render('@startuml\nA -> B\n@enduml'), graphviz.render('digraph { a -> b }'), diagram.render('graph TD\n  X --> Y')]) {
      expect(d.svg.startsWith('<svg xmlns="http://www.w3.org/2000/svg"')).toBe(true)
      expect(d.width).toBeGreaterThan(0)
      expect(d.height).toBeGreaterThan(0)
      expect(d.svg).toContain(`width="${d.width}" height="${d.height}"`)
    }
  })

  test('several drawings per source; detection', () => {
    expect(plantuml.renderEach('@startuml\nA -> B\n@enduml\n@startmindmap\n* Root\n** Leaf\n@endmindmap')).toHaveLength(2)
    expect(graphviz.renderEach('digraph a { x -> y }\ngraph b { p -- q }')).toHaveLength(2)
    expect(diagram.detect('@startuml\nA -> B\n@enduml')).toBe('plantuml')
    expect(diagram.detect('strict digraph { a -> b }')).toBe('graphviz')
    expect(diagram.detect('sequenceDiagram\n  A->>B: hi')).toBe('mermaid')
    expect(diagram.detect('just text')).toBeNull()
    expect(diagram.renderEach('digraph { a -> b }\ndigraph { c -> d }')).toHaveLength(2)
    expect(diagram.render('A -> B : hi', 'plantuml').svg).toContain('>hi</text>')
  })

  test("errors are the package's DiagramError", () => {
    for (const [fn, src] of [
      [() => mermaid.render('gitGraph\n  commit'), 'gitGraph'],
      [() => plantuml.render('@startgantt\n[T] lasts 2 days\n@endgantt'), 'gantt'],
      [() => graphviz.render('nothing here'), 'graph'],
      [() => diagram.render('nothing here'), 'Not a Mermaid'],
    ] as [() => unknown, string][]) {
      let err: unknown
      try {
        fn()
      } catch (e) {
        err = e
      }
      expect(err).toBeInstanceOf(Error)
      expect((err as Error).name).toBe('DiagramError')
      expect((err as Error).message).toContain(src)
    }
    expect(() => mermaid.render('gitGraph')).toThrow(mermaid.DiagramError)
    expect(() => diagram.render('x')).toThrow(diagram.DiagramError)
  })
})

describe('@p10node/markdown', () => {
  const md = markdown.render

  // (each level is a call that reads its lines again: 50,000 of them overflowed the stack)
  test('quotes and lists inside one another, to 100 levels; what is deeper is text', () => {
    const from = performance.now()
    for (const mark of ['>', '- ']) {
      const html = md(mark.repeat(50_000) + 'x')
      expect(html.split(mark === '>' ? '<blockquote>' : '<li>').length - 1).toBe(100)
      expect(html).toContain(mark === '>' ? '&gt;&gt;x' : '- - x')
    }
    expect(performance.now() - from).toBeLessThan(2000)
    expect(md('>'.repeat(100) + ' x').split('<blockquote>').length - 1).toBe(100)
    expect(md('>'.repeat(100) + ' x')).toContain('<p>x</p>')
  })

  // (a wide header over many short rows: as many cells as their product; GitHub's renderer stops at the same number)
  test('a table adds at most 500,000 empty cells to short rows', () => {
    const html = md('a|'.repeat(1000) + '\n' + '-|'.repeat(1000) + '\n' + 'b\n'.repeat(1000))
    expect(html.split('<td>').length - 1).toBe(501_000)
    expect(md('a|b\n-|-\nc')).toContain('<tr><td>c</td><td></td></tr>')
  })

  test('the tables of one document share that limit', () => {
    const table = 'a|'.repeat(1000) + '\n' + '-|'.repeat(1000) + '\n' + 'b\n'.repeat(400)
    const html = md(`${table}\n${table}\n${table}`)
    // 1,200 rows of one cell each, and 500,000 empty ones among them
    expect(html.split('<table>').length - 1).toBe(3)
    expect(html.split('<td>').length - 1).toBe(501_200)
  })

  test('blocks: headings (ids), paragraphs, rules, quotes, code', () => {
    expect(md('# One\n\nText *a* **b** ~~c~~ `d`\n\nTwo\n---\n\n***\n\n> q\nlazy\n\n    code\n\n```js\nx < 1\n```')).toBe(
      [
        '<h1 id="one">One</h1>',
        '<p>Text <em>a</em> <strong>b</strong> <del>c</del> <code>d</code></p>',
        '<h2 id="two">Two</h2>',
        '<hr>',
        '<blockquote>\n<p>q\nlazy</p>\n</blockquote>',
        '<pre><code>code\n</code></pre>',
        '<pre><code class="language-js">x &lt; 1\n</code></pre>',
      ].join('\n'),
    )
    expect(md('# A\n# A\n## Hello, *World*!', { headingIds: true })).toBe('<h1 id="a">A</h1>\n<h1 id="a-1">A</h1>\n<h2 id="hello-world">Hello, <em>World</em>!</h2>')
    expect(md('# A', { headingIds: false })).toBe('<h1>A</h1>')
  })

  test('lists: tight, loose, nested, numbered from n, tasks', () => {
    expect(md('- a\n- b\n  - c\n- [ ] d\n- [x] e')).toBe(
      '<ul>\n<li>a</li>\n<li>b\n<ul>\n<li>c</li>\n</ul></li>\n<li class="task-list-item"><input type="checkbox" disabled> d</li>\n<li class="task-list-item"><input type="checkbox" disabled checked> e</li>\n</ul>',
    )
    expect(md('3. x\n\n4. y')).toBe('<ol start="3">\n<li><p>x</p></li>\n<li><p>y</p></li>\n</ol>')
    // a list changes type: two lists
    expect(md('- a\n* b')).toBe('<ul>\n<li>a</li>\n</ul>\n<ul>\n<li>b</li>\n</ul>')
  })

  test('tables with alignment and escaped pipes', () => {
    expect(md('| a | b |\n|:-:|--:|\n| 1 | x \\| y |')).toBe(
      '<table>\n<thead>\n<tr><th style="text-align:center">a</th><th style="text-align:right">b</th></tr>\n</thead>\n<tbody>\n<tr><td style="text-align:center">1</td><td style="text-align:right">x | y</td></tr>\n</tbody>\n</table>',
    )
  })

  test('links and pictures: inline, reference, auto, bare', () => {
    expect(md('[a](https://a.com "T") [b][r] [r] <https://c.com> www.d.com ![i](/p.png)\n\n[r]: https://r.com')).toBe(
      '<p><a href="https://a.com" title="T">a</a> <a href="https://r.com">b</a> <a href="https://r.com">r</a> <a href="https://c.com">https://c.com</a> <a href="http://www.d.com">www.d.com</a> <img src="/p.png" alt="i"></p>',
    )
  })

  test('safe: HTML is text, script links and pictures are dropped', () => {
    const html = md('<script>alert(1)</script>\n\n[x](javascript:alert(1)) [y](JaVaScRiPt:alert(1)) ![z](javascript:alert(1)) ![w](data:text/html;base64,AAAA) ![ok](data:image/png;base64,AAAA)\n\n<img src=x onerror=alert(1)> "quoted" & `<b>`')
    expect(html).not.toMatch(/<script|<img src="x|javascript:|data:text/i)
    expect(html).toContain('&lt;script&gt;alert(1)&lt;/script&gt;')
    expect(html).toContain('<img src="data:image/png;base64,AAAA" alt="ok">')
    expect(html).toContain('&lt;img src=x onerror=alert(1)&gt; &quot;quoted&quot; &amp; <code>&lt;b&gt;</code>')
    // link text stays when the target is dropped
    expect(html).toContain('<p>x y z w')
  })

  test('safe: a scheme hidden by escaped punctuation is still a script link', () => {
    const html = md(String.raw`[a](javascript\:alert(1)) [b](JaVaScRiPt\:alert(1)) ![d](javascript\:alert(1)) [e](https\://example.org/a\_b)`)
    expect(html).not.toMatch(/javascript:/i)
    expect(html).toContain('<p>a b d')
    // escaped punctuation in an address that is safe is the character itself
    expect(html).toContain('<a href="https://example.org/a_b">e</a>')
  })

  test('marks that nothing closes: a megabyte of them is read once (each was read to the end of the text from the last)', () => {
    const cases: [string, string][] = [
      ['**a ', '**a '.repeat(250_000)],
      ['***a ', '***a '.repeat(200_000)],
      ['__a ', '__a '.repeat(250_000)],
      ['*a _a ~~a ', '*a _a ~~a '.repeat(100_000)],
      ['[', '['.repeat(1_000_000)],
      ['[ then [x]', '['.repeat(300_000) + '[x]'.repeat(200_000)],
      ['[a](<', '[a](<'.repeat(200_000)],
      ['[a](u (', '[a](u ('.repeat(150_000) + ')'],
      ['[a](u "', '[a](u "'.repeat(150_000)],
      ['![a](', '![a]('.repeat(200_000)],
      ['backticks, then text', '`'.repeat(500_000) + 'a'.repeat(500_000)],
      ['runs of backticks of every length', Array.from({ length: 1400 }, (_, k) => '`'.repeat(k + 1) + 'a').join('')],
      ['# a, spaces, b', '# a' + ' '.repeat(1_000_000) + 'b'],
      ['a, spaces, b', 'a' + ' '.repeat(1_000_000) + 'b\nc'],
      ['```, spaces, `', '```' + ' '.repeat(1_000_000) + '`'],
      ['a|b, then -, spaces, x', 'a|b\n-' + ' '.repeat(1_000_000) + 'x'],
    ]
    for (const [name, text] of cases) {
      const t = performance.now()
      md(text, { diagrams: false })
      // (each took minutes; well under a second now, in the slow VM too)
      expect([name, performance.now() - t < 5000]).toEqual([name, true])
    }
  }, 120_000)

  test('a table needs as many cells in its header as in the line under it', () => {
    // (two columns over one rule was a table with no rows)
    expect(md('a | b\n---', { headingIds: false })).toBe('<h2>a | b</h2>')
    expect(md('a | b\n--- | ---\n1 | 2', { headingIds: false })).toContain('<th>a</th><th>b</th>')
    expect(md('| a |\n| --- |\n| 1 |', { headingIds: false })).toContain('<th>a</th>')
  })

  test('code spans, links and emphasis read in one pass are what they were', () => {
    // a run of backticks that no other closes is tried without its first one
    expect(md('``a` and `b` and ``c`d`` and ``` e ``` and `f')).toBe('<p><code>a` and `b` and </code>c<code>d`` and ``` e ``` and </code>f</p>')
    expect(md('[a [b] c](u "t") [d](<u v> \'t\') [e](u(v)w) ![alt](src (t)) [f]( u ) [g](u')).toBe(
      '<p><a href="u" title="t">a [b] c</a> <a href="u v" title="t">d</a> <a href="u(v)w">e</a> <img src="src" alt="alt" title="t"> <a href="u">f</a> [g](u</p>',
    )
    expect(md('[a](<u>x) [b](u "t" x) [c](u\n"t") [[d]](u) [e [f](u)')).toBe('<p><a href="u&gt;x">a</a> [b](u &quot;t&quot; x) <a href="u" title="t">c</a> <a href="u">[d]</a> [e <a href="u">f</a></p>')
    expect(md('***a*** **b** __c__ *d* _e_ ~~f~~ a_b_c a__b__c 2*3*4 **x *y* z** _𝐀_ 𝐀_b_')).toBe(
      '<p><strong><em>a</em></strong> <strong>b</strong> <strong>c</strong> <em>d</em> <em>e</em> <del>f</del> a_b_c a__b__c 2<em>3</em>4 <strong>x <em>y</em> z</strong> <em>𝐀</em> 𝐀_b_</p>',
    )
    expect(md('a  \nb   \nc \nd')).toBe('<p>a<br>\nb<br>\nc \nd</p>')
    expect(md('# a  ##  \n# b#\n#  ##\n####### x\n#\n### c ###')).toBe('<h1 id="a">a</h1>\n<h1 id="b">b#</h1>\n<h1 id="section">##</h1>\n<p>####### x</p>\n<h1 id="section-1"></h1>\n<h3 id="c">c</h3>')
    expect(md('``` js  extra\nx\n```\n\n```a`b\ny')).toBe('<pre><code class="language-js">x\n</code></pre>\n<p>``<code>a</code>b\ny</p>')
    expect(md('a|b\n-|-\n1|2\n\nd|e\n- | - x')).toBe('<table>\n<thead>\n<tr><th>a</th><th>b</th></tr>\n</thead>\n<tbody>\n<tr><td>1</td><td>2</td></tr>\n</tbody>\n</table>\n<p>d|e</p>\n<ul>\n<li>| - x</li>\n</ul>')
  })

  test('diagram code blocks are drawn, unless asked not to; a broken one shows why', () => {
    const src = '```mermaid\ngraph LR\n  A --> B\n```\n\n```plantuml\nA -> B\n```\n\n~~~dot\ndigraph { a -> b }\n~~~'
    expect(noSvg(md(src))).toBe('<figure class="md-diagram md-mermaid"><svg/></figure>\n<figure class="md-diagram md-plantuml"><svg/></figure>\n<figure class="md-diagram md-graphviz"><svg/></figure>')
    expect(md('```mermaid\ngraph LR\n  A --> B\n```', { diagrams: false })).toBe('<pre><code class="language-mermaid">graph LR\n  A --&gt; B\n</code></pre>')
    expect(md('```mermaid\ngitGraph\n```')).toBe(
      '<div class="md-diagram-error"><p>Mermaid diagram not drawn: Mermaid “gitGraph” diagrams are not supported yet</p><pre><code class="language-mermaid">gitGraph\n</code></pre></div>',
    )
  })
})
