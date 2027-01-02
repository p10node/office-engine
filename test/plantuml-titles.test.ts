import { describe, expect, test } from 'bun:test'
import { renderDiagrams } from '../src/core/diagram'
import { parsePlantUml } from '../src/core/diagram/plantuml'
import type { TreeNode } from '../src/core/diagram/charts'

const whole = (body: string) => (body.startsWith('@start') ? body : `@startuml\n${body}\n@enduml`)
const block = (body: string) => parsePlantUml(whole(body))[0]
const graph = (body: string) => {
  const m = block(body)
  if (m.t !== 'graph') throw new Error(`a ${m.left?.what}`)
  return m.graph
}
/** the boxes, each with its members or its text */
const boxes = (body: string) => graph(body).nodes.map((n) => (n.sections ? [n.label, ...n.sections.slice(1).flatMap((s) => s.rows.flat())].join(' | ') : n.label || n.shape))
const links = (body: string) => graph(body).edges.map((e) => `${e.from} > ${e.to}${e.label ? `: ${e.label}` : ''}`)
const picture = (body: string) => renderDiagrams('plantuml', whole(body))[0]
/** the texts of the picture, its title among them */
const texts = (body: string) => [...picture(body).svg.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1])
/** what the picture says is not drawn */
const note = (body: string) => picture(body).note ?? ''
const title = (body: string) => {
  const m = block(body)
  return m.t === 'graph' ? m.graph.title : m.t === 'sequence' ? m.seq.title : m.t === 'tree' ? m.title : undefined
}

describe('PlantUML: the words of the language are text in the body of a class', () => {
  // https://plantuml.com/class-diagram, "Adding methods"; https://plantuml.com/commons, "Title", "Footer and header"
  test('a member called `title` is no title', () => {
    expect(boxes('class Film {\n  title : String\n  year : int\n}')).toEqual(['Film | title : String | year : int'])
    expect(title('class Film {\n  title : String\n  year : int\n}')).toBeUndefined()
    expect(boxes('class Book {\n  title\n  pages\n}\nclass Shelf')).toEqual(['Book | title | pages', 'Shelf'])
    expect(title('title The shop\nclass Film {\n  title : String\n}')).toBe('The shop')
  })

  test('nor is one called as another word that is left out of a diagram', () => {
    const members = ['header text', 'footer : String', 'legend', 'caption : text', 'hide', 'show()', 'remove(id)', 'set : Set', 'scale 2', 'page : int', 'newpage', 'sprite', 'skinparam', 'left to right direction']
    for (const how of ['class', 'interface', 'enum', 'object', 'entity']) expect(boxes(`${how} X {\n${members.join('\n')}\n}`)).toEqual([['X', ...members].join(' | ')])
    expect(boxes('map M {\ntitle => a\n}\njson J {\n"a": {\n"b": 1\n},\n"title": "x"\n}')).toHaveLength(2)
    expect(title('json J {\n"a": {\n"b": 1\n},\ntitle\n}\ntitle After')).toBe('After')
  })

  test('the members do not tell the kind of the diagram', () => {
    for (const member of ['create()', 'activate()', 'deactivate()', 'return : bool', 'loop : bool', 'alt : int', 'participant : Person', 'autonumber : int', 'start', 'stop', 'items : Item[*]', '== more ==', ': x', 'while (x)'])
      expect([member, links(`class User {\nname : String\n${member}\n}\nUser --> Order`)]).toEqual([member, ['User > Order']])
    expect(boxes('enum Command {\nstart\nstop\n}')).toEqual(['Command | start | stop'])
  })

  test('whatever the name has in quotes, and whatever is behind the brace', () => {
    for (const name of ['Film...', 'Film--maker', 'a -> b']) expect(boxes(`class "${name}" as F {\ntitle : String\ncreate()\n}`)).toEqual([`${name} | title : String | create()`])
    expect(boxes("class Film {\ntitle : String\n} /' of it '/")).toEqual(['Film | title : String'])
    expect(boxes("start\n:read\ntitle of the book; /' slowly '/\nstop")).toEqual(['start', 'read\ntitle of the book', 'end'])
  })

  test('a body that nothing closes takes no line after it with it', () => {
    expect(title('class A {\nx\ntitle The shop')).toBe('The shop')
  })
})

describe('PlantUML: they are text in a note, an action and a box of several lines too', () => {
  test('in a note, which tells nothing of the kind either', () => {
    const body = 'Ann -> Bob : hi\nnote right\nShow the list\ntitle is empty\npage 2\nend note'
    expect(block(body).t).toBe('sequence')
    expect(texts(body)).toEqual(expect.arrayContaining(['Show the list', 'title is empty', 'page 2']))
    expect(title(body)).toBeUndefined()
    expect(boxes('class A\nnote left of "A"\nhide and seek\nend note')).toEqual(['A', 'hide and seek'])
    // (`binary x with`, `clock x as` begin the lines of a timing diagram)
    expect(boxes('start\n:find it;\nnote right\nbinary search with a pivot\nend note\nstop')).toContain('binary search with a pivot')
  })

  test('in an action of several lines', () => {
    expect(boxes('start\n:read\ntitle of the book\npage 3;\nstop')).toEqual(['start', 'read\ntitle of the book\npage 3', 'end'])
    expect(title('start\n:a;\ntitle The shop\n:b;\nstop')).toBe('The shop')
    // (one that ends with the sign of its shape, as the next begins: no action of several lines)
    expect(title('start\n:a|\ntitle The shop\n:b;\nstop')).toBe('The shop')
  })

  test('in a box of a mind map', () => {
    const show = (n: TreeNode): string[] => [n.label, ...n.children.flatMap(show)]
    const m = block('@startmindmap\n* root\n**:one\ntitle two\npage 3;\n** last\n@endmindmap')
    expect(m.t === 'tree' && show(m.root)).toEqual(['root', 'one\ntitle two\npage 3', 'last'])
    // (`#_` is a box without a frame, and a line that begins with a colon is one of its text)
    const plain = block('@startmindmap\n# root\n#_:one\n:two\ntitle three;\n@endmindmap')
    expect(plain.t === 'tree' && [plain.title, show(plain.root)]).toEqual([undefined, ['root', 'one\n:two\ntitle three']])
  })

  test('an item of a list in an activity is no such box', () => {
    for (const mark of ['-', '*', '**']) {
      const body = `${mark}:one\ntitle The shop\n:two;`
      expect([mark, block(body).t, title(body), boxes(body).includes('two')]).toEqual([mark, 'graph', 'The shop', true])
    }
  })

  test('a link of a thing called Note begins no note', () => {
    for (const link of ['Note --> Page', 'Note "1" --> "*" Page', 'Note }o--|| Page', 'Note #-- Page', 'Note::text --> Page']) {
      const body = `entity Note\nentity Page\n${link}\ntitle The shop\nhide circle\nnote right of Page\ntitle is empty\nend note`
      expect([link, title(body), note(body), boxes(body).includes('title is empty')]).toEqual([link, 'The shop', '', true])
    }
  })

  test('a note that nothing closes takes no line after it with it', () => {
    expect(title('Ann -> Bob : hi\nnote right\ntitle The shop')).toBe('The shop')
  })

  test('the directives of a diagram in a note are left out as before', () => {
    expect(texts('Ann -> Bob : hi\nnote right\n{{\nscale 0.5\nactor User\n}}\nend note')).not.toContain('scale 0.5')
  })
})

describe('PlantUML: titles and the words around a diagram', () => {
  test('a title may begin with a mark', () => {
    for (const [text, shown] of [['**Login**', 'Login'], ['<b>Login</b>', 'Login'], ['<size:18><b>Login</b></size> page', 'Login page'], ['*Login*', '*Login*'], ['.NET service', '.NET service'], ['- Login -', '- Login -'], ['| Login |', '| Login |'], [': Login', 'Login']])
      for (const body of ['Ann -> Bob : hi', 'class A', 'start\n:a;\nstop']) expect([text, title(`title ${text}\n${body}`), note(`title ${text}\n${body}`)]).toEqual([text, shown, ''])
  })

  test('a link of a thing called so is a link', () => {
    expect(links('class title\ntitle --> B : x\ntitle <|-- C\nB ..> title')).toEqual(['title > B: x', 'title > C', 'B > title'])
    // (each of these lines was left out)
    expect(links('Header --> Page : has\nHeader *-- Logo\nFooter <|-- SmallFooter')).toEqual(['Header > Page: has', 'Header > Logo', 'Footer > SmallFooter'])
  })

  // https://plantuml.com/class-diagram, "Label on relations"
  test('with a number, a role, a member or a colour in front of the arrow too', () => {
    for (const word of ['Title', 'Header', 'Footer', 'Caption', 'Legend', 'Page', 'Set', 'Scale', 'Show', 'Hide', 'Remove', 'Restore', 'Sprite', 'Newpage', 'MainFrame', 'Skinparam'])
      for (const arrow of ['"1" --> "*"', '"1" *-- "1"', '"role" o--', '"1" -- "2"', '-[#red]->', '-left->', '+--', '}|--||', '||--o{', '::size -->']) {
        const body = `class ${word}\nclass Section\n${word} ${arrow} Section : has`.replace(' ::', '::')
        expect([word, arrow, boxes(body), graph(body).edges.map((e) => e.label), title(body)]).toEqual([word, arrow, [word, 'Section'], ['has'], undefined])
      }
    // (two links were the whole text, "The diagram has no nodes")
    expect(links('Page "1" -- "2" Section\nPage "1" -- "2" Footer')).toEqual(['Page > Section', 'Page > Footer'])
    const messages = block('Page -> CJ : load\nPage o<-- CJ : update')
    expect(messages.t === 'sequence' && messages.seq.events.map((e) => e.t === 'msg' && e.text)).toEqual(['load', 'update'])
    expect(boxes('scale .5\nclass A\nscale .5')).toEqual(['A'])
  })

  test('a title and a header may begin with a dash', () => {
    for (const body of ['Ann -> Bob : hi', '[A] -- [B]', '[*] --> A', 'start\n:a;\nstop']) {
      for (const line of ['header - Draft', 'footer -- Draft', 'caption .. Draft', 'header -Draft']) expect([line, picture(`${line}\n${body}`)]).toEqual([line, picture(body)])
      for (const text of ['- Draft', '-- Draft', '.NET', '"Shop" -> cart']) expect([text, block(`title ${text}\n${body}`).t, title(`title ${text}\n${body}`)]).toEqual([text, block(body).t, text])
    }
    expect(links('class Header\nHeader - Logo')).toEqual(['Header > Logo'])
    expect(links('Page *-- Header\nHeader - Logo')).toEqual(['Page > Header', 'Header > Logo'])
  })

  test('so is a member of one', () => {
    expect(boxes('class title\ntitle : String')).toEqual(['title | String'])
    expect(boxes('Page --> Header\nHeader : size\nHeader: pack()')).toEqual(['Page', 'Header | size | pack()'])
    expect(boxes('class "The header" as header\nheader : size')).toEqual(['The header | size'])
  })

  test('header, footer and caption are left out with a colon too', () => {
    expect(boxes('header: The shop\nfooter: page %page%\ncaption: Fig. 1\nclass A')).toEqual(['A'])
    expect(note('header: The shop\nclass A')).toBe('')
  })
})

test('PlantUML: a class called `start` is none of the circles of `(*)`', () => {
  expect(boxes('class start\nstart --> Engine')).toEqual(['start', 'Engine'])
  expect(graph('(*) --> "Read it"\n"Read it" --> (*)').nodes.map((n) => `${n.label} ${n.shape}`).sort()).toEqual([' end', ' start', 'Read it rect'])
})

describe('PlantUML: a comment begins a line or ends it', () => {
  test('within a line its signs are text', () => {
    const body = `Ann -> Bob : "it's /' one"\nBob -> Ann : ['/login', '/']\nnote left : '/' or '/x/'`
    expect(texts(body)).toEqual(expect.arrayContaining(["it's /' one", "['/login', '/']", "'/' or '/x/'"]))
    expect(note(body)).toBe('')
  })

  test('the others are left out as before', () => {
    const body = "/' one '/ Ann -> Bob : hi\nBob -> Ann : two /' not this '/\n/' nor\nthis '/\nAnn -> Bob : x /'''nor this'''/ y"
    expect(texts(body)).toEqual(expect.arrayContaining(['hi', 'two', 'x  y']))
    expect(texts(body).join()).not.toContain('this')
    expect(boxes("class A { /' white '/\nsize : int /' of it '/\n/' all\nof it '/\ntitle\n}")).toEqual(['A | size : int | title'])
    expect(links("!define LINE --> /' the line '/\nclass A\nA LINE B")).toEqual(['A > B'])
  })
})

test('PlantUML: what strangers write in titles and members stays text', () => {
  const evil = '<script>alert(1)</script><img src=x onerror="alert(1)">&lt;b&gt;'
  for (const body of [`title ${evil}\nclass A`, `title **${evil}**\nAnn -> Bob`, `class A {\ntitle ${evil}\nheader ${evil}\n}`, `Ann -> Bob : /' ${evil}`, `Ann -> Bob\nnote left\nhide ${evil}\nend note`]) {
    const { svg } = picture(body)
    expect(svg).not.toMatch(/<(?:script|img|b)\b/)
    expect(svg).not.toMatch(/&(?!lt;|gt;|quot;|amp;)/)
  }
})

test('PlantUML: texts that begin again and again and never end take no longer', () => {
  const many = (line: string, last: string) => `@startuml\n${`${line}\n`.repeat(40_000)}${last}\n@enduml`
  // (the longest lines, as many as the longest text has)
  const rules = (begin: string) => `@startuml\n${`${begin}${'='.repeat(3_900)}\n`.repeat(120)}class A\nHeader : a\n@enduml`
  const t = performance.now()
  for (const text of [many('#a:b', ':c\nd;'), many(':a', 'b;'), many('note left', 'a'), many('class A {', 'a'), many("/' a", 'b'), many('title /', 'title'), many('Header : a', 'class Header'), rules('title -'), rules('header -')])
    try {
      parsePlantUml(text)
    } catch {
      // (too many boxes, or nothing that can be drawn)
    }
  expect(performance.now() - t).toBeLessThan(8000)
})
