import { describe, expect, test } from 'bun:test'
import { markdownToHtml } from '../src/core/convert'
import { htmlToParas } from '../src/core/html'
import { anchorName, openHref, safeHref } from '../src/core/url'
import { cleanName } from '../src/core/names'
import type { Block } from '../src/core/docx/types'
import { anchorBlock } from '../src/react/docx/anchors'

describe('safeHref', () => {
  test('web, mail, phone, FTP, relative and in-document links are kept as they are', () => {
    for (const u of ['https://example.org/a?b=1#c', 'HTTP://X.Y', 'mailto:a@b.c', 'tel:+84123', 'sms:+84123', 'ftp://f.example', '#_Toc1', 'other.docx', '../a/b.html', '//cdn.example/x', '?q=1'])
      expect(safeHref(u)).toBe(u)
  })

  // (the trim of its ends took the square of the length: over 10 s here)
  test('a target with a long run of spaces inside is read once', () => {
    const u = 'a' + ' '.repeat(200_000) + 'a'
    const from = performance.now()
    expect(safeHref(u)).toBe(u)
    expect(safeHref('  javascript:x')).toBeUndefined()
    expect(performance.now() - from).toBeLessThan(1000)
  })

  test('script, data and other schemes are dropped, however they are disguised', () => {
    for (const u of [
      'javascript:alert(1)',
      'JavaScript:alert(1)',
      '  javascript:alert(1)',
      '\u0000javascript:alert(1)',
      'java\tscript:alert(1)',
      'java\nscript:alert(1)',
      'jav\r\nascript:alert(1)',
      'vbscript:msgbox(1)',
      'data:text/html,<script>alert(1)</script>',
      'file:///etc/passwd',
      'C:\\Users\\a.docx',
      'blob:https://x/1',
    ])
      expect(safeHref(u)).toBeUndefined()
    expect(safeHref('')).toBeUndefined()
    expect(safeHref(undefined)).toBeUndefined()
    expect(safeHref(null)).toBeUndefined()
  })

  test('a control character inside the scheme makes it a relative path, as in a browser', () => {
    expect(safeHref('java\u0000script:alert(1)')).toBe('java\u0000script:alert(1)')
  })
})

describe('openHref: what a view follows', () => {
  test('an absolute address with a safe scheme', () => {
    for (const u of ['https://example.org/a?b=1#c', 'HTTP://X.Y', 'mailto:a@b.c', 'tel:+84123', 'sms:+84123', 'ftp://f.example', 'ftps://f.example']) expect(openHref(u)).toBe(u)
  })

  test('what is given back is the address as the browser takes it: no spaces around it, no tab inside', () => {
    expect(openHref(' https://example.org ')).toBe('https://example.org')
    expect(openHref('ht\ttps://example.org')).toBe('https://example.org')
    expect(openHref('\n mailto:a@b.c')).toBe('mailto:a@b.c')
  })

  test('a scheme that is only there once an entity is decoded is no scheme to the browser: not followed', () => {
    // (each of these is a relative path for `new URL(target, 'https://app.example/a/b/view')`: it stays in the application)
    for (const u of ['mailto&colon;/../../../logout?all=1', 'tel&colon;/../../delete', 'https&colon;//../../logout', 'https:&tab;//../../logout', 'https&#58;//x.example/', 'mailto&#x3a;a@b.c']) {
      expect(openHref(u)).toBeUndefined()
      expect(new URL(u, 'https://app.example/a/b/view').origin).toBe('https://app.example')
    }
  })

  test('a relative target is not followed: it would be read against the host application’s address', () => {
    for (const u of ['/logout?all=1', 'other.docx', '../a/b.html', '//cdn.example/x', '\\\\host\\x', '?q=1', '#/route', '#top', 'www.example.org', 'https:logout', 'https:/logout', 'http:x', 'java\u0000script:alert(1)'])
      expect(openHref(u)).toBeUndefined()
    for (const u of ['javascript:alert(1)', ' java\tscript:alert(1)', 'data:text/html,x', 'vbscript:x', 'file:///etc/passwd', '', undefined, null]) expect(openHref(u)).toBeUndefined()
  })

  test('a place in the same document is named apart from a route', () => {
    for (const [u, name] of [['#_Toc1', '_Toc1'], ['#getting-started', 'getting-started'], ['#%C3%A9t%C3%A9', '%C3%A9t%C3%A9']]) expect(anchorName(u)).toBe(name)
    for (const u of ['#', '#/route', '#!/route', '#a/b', '#?q=1', '#access_token=1&x=2', '/page#a', 'https://example.org/#a', undefined]) expect(anchorName(u)).toBeUndefined()
  })

  test('the place: a bookmark (in a table too), else a heading by its words, else nowhere', () => {
    const p = (text: string, more: { bm?: string[]; outline?: number } = {}) => ({ t: 'p', ps: { outline: more.outline }, runs: [{ t: 'text', text, s: {} }], bm: more.bm }) as unknown as Block
    const cell = { t: 'tbl', rows: [{ cells: [{ blocks: [p('x', { bm: ['InCell'] })] }] }] } as unknown as Block
    const blocks = [p('Getting started', { outline: 0 }), p('body', { bm: ['_Toc1'] }), cell, p('Getting started', { outline: 1 }), p('Été & 2!', { outline: 1 })]
    const at = (n: string) => anchorBlock(blocks, n)
    expect([at('_toc1'), at('InCell'), at('getting-started'), at('getting-started-1'), at('%C3%A9t%C3%A9--2'), at('_top'), at('body'), at('%')]).toEqual([1, 2, 0, 3, 4, 0, -1, -1])
  })
})

describe('a name from a file', () => {
  test('loses the characters that change the direction of text, keeps its letters', () => {
    expect(cleanName('report\u202efdp.exe')).toBe('reportfdp.exe')
    expect(cleanName('a\u061c\u200e\u200f\u202a\u202b\u202c\u202d\u202e\u2066\u2067\u2068\u2069b')).toBe('ab')
    for (const n of ['تقرير.pdf', 'דוח 2026.docx', 'résumé 👩‍💻.txt']) expect(cleanName(n)).toBe(n)
  })
})

describe('imported links use the same rule', () => {
  const hrefs = (html: string) => htmlToParas(html).flatMap((p) => p.runs.map((r) => (r.t === 'text' ? r.href : undefined)))

  test('HTML and Markdown keep the text of a script or data link, not the link', () => {
    expect(hrefs('<p><a href="https://ok.example">a</a><a href="data:text/html,x">b</a><a href="vbscript:x">c</a><a href="java&#9;script:x">d</a></p>')).toEqual([
      'https://ok.example',
      undefined,
      undefined,
      undefined,
    ])
    const md = markdownToHtml('[a](https://ok.example) [b](data:text/html,x) [c](javascript:x)')
    expect(md).toContain('<a href="https://ok.example">a</a>')
    expect(md).not.toContain('data:')
    expect(md).not.toContain('javascript:')
  })
})
