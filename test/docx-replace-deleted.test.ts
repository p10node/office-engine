/** Find and Replace leave text marked as deleted alone (#743) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Inline, Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { findLive } from '../src/react/docx/track'
import { bareDocx } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

const shown = (p: Paragraph) => p.runs.map((r) => (r.t !== 'text' ? '*' : r.tc ? `[${r.tc.k} ${r.text}]` : r.text)).join('')

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  const p = (i: number) => st.blocks[i] as Paragraph
  return {
    ed,
    found: (q: string) => st.blocks.map((_, i) => findLive(p(i).runs, q, Infinity)),
    /** the match first found, replaced */
    one: (q: string, by: string) => {
      const i = st.blocks.findIndex((_, i) => findLive(p(i).runs, q, 1).length)
      const [a, b] = findLive(p(i).runs, q, 1)[0]
      ed.replaceText(String(i), a, b, by)
    },
    all: (q: string, by: string) => st.blocks.forEach((_, i) => findLive(p(i).runs, q, Infinity).reverse().forEach(([a, b]) => ed.replaceText(String(i), a, b, by))),
    every: () => st.blocks.flatMap((_, i) => p(i).runs),
    runs: () => p(0).runs.flatMap((r) => (r.t === 'text' ? [r] : [])),
    text: () => st.blocks.map((b) => shown(b as Paragraph)),
    saved: async () => {
      while (ed.busy) await Bun.sleep(1)
      return (await load(await client.call('save'))).text()
    },
  }
}
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const del = (text: string, id = 1, rPr = '') => `<w:del w:id="${id}" w:author="Alice"><w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`
const ins = (text: string, id = 2) => `<w:ins w:id="${id}" w:author="Alice">${run(text)}</w:ins>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
const open = async (...paras: string[]) => load(await bareDocx(paras.join('')))

describe('Find and Replace beside tracked deletions (#743)', () => {
  test('a word in a deletion is not found, and not replaced; accepted, the text is as it reads', async () => {
    const x = await open(p(run('Penalty: '), del('five dollars a day'), ins('as the law says')), p(run('Price: 10 dollars')))
    expect(x.found('dollars')).toEqual([[], [[10, 17]]])
    x.all('dollars', 'euros')
    const want = ['Penalty: [del five dollars a day][ins as the law says]', 'Price: 10 euros']
    expect(x.text()).toEqual(want)
    expect(await x.saved()).toEqual(want)
    x.ed.review(true, true)
    expect(x.text()).toEqual(['Penalty: as the law says', 'Price: 10 euros'])
  })

  test('suggesting: each match is replaced once, one after the other', async () => {
    const x = await open(p(run('Alice pays and Alice signs')))
    x.ed.setTracking(true)
    // (wherever the caret is)
    x.ed.input.lastSel = { a: { pa: '0', o: 15 }, f: { pa: '0', o: 15 } }
    x.one('Alice', 'Bob')
    x.ed.input.lastSel = { a: { pa: '0', o: 1 }, f: { pa: '0', o: 1 } }
    x.one('Alice', 'Bob')
    expect(x.found('Alice')).toEqual([[]])
    expect(x.text()).toEqual(['[del Alice][ins Bob] pays and [del Alice][ins Bob] signs'])
    x.ed.undo()
    expect(x.text()).toEqual(['[del Alice][ins Bob] pays and Alice signs'])
  })

  test('a match that goes across a deletion: replaced, the deletion stays; one step to undo', async () => {
    for (const tracking of [false, true]) {
      const x = await open(p(run('pay five '), del('hundred '), run('dollars now, '), del('no'), run('five'), del('ty', 3), run(' dollars')))
      expect(x.found('five dollars')).toEqual([[[4, 24], [32, 46]]])
      x.ed.setTracking(tracking)
      x.all('five dollars', 'ten euros')
      const want = tracking
        ? 'pay [del five ][del hundred ][del dollars][ins ten euros] now, [del no][del five][del ty][del  dollars][ins ten euros]'
        : 'pay ten euros[del hundred ] now, [del no]ten euros[del ty]'
      expect(x.text()).toEqual([want])
      expect(await x.saved()).toEqual([want])
      x.ed.undo()
      x.ed.undo()
      expect(x.text()).toEqual(['pay five [del hundred ]dollars now, [del no]five[del ty] dollars'])
      x.all('five dollars', '')
      x.ed.review(true, true)
      expect(x.text()).toEqual(['pay  now, '])
    }
  })

  test('rejected afterwards, the deleted text is back beside the new', async () => {
    const x = await open(p(run('pay five '), del('hundred '), run('dollars')))
    x.all('five dollars', 'ten euros ')
    x.ed.review(false, true)
    expect(x.text()).toEqual(['pay ten euros hundred '])
  })

  test('the look of the new text is that of any other replacement', async () => {
    const looks = async (gone: string) => {
      const x = await open(p(run('a '), run('fi', '<w:b/>'), gone, run('ve b', '<w:b/>')))
      x.all('five', 'ten')
      // (letter by letter: where one run ends says nothing of how the text looks)
      return x.runs().filter((r) => !r.tc).flatMap((r) => [...r.text].map((c) => [c, !!r.s.b]))
    }
    expect(await looks(del('x'))).toEqual(await looks(''))
  })

  // (Bold pressed with nothing selected is for what is typed there next)
  for (const tracking of [false, true])
    test(`a format picked at the caret is not that of the new text${tracking ? ', as a change' : ''} (#1595)`, async () => {
      for (const all of [true, false])
        for (const [pa, o] of [['0', 0], ['0', 2], ['0', 6], ['1', 7]] as const) {
          const x = await open(p(run('We pay five')), p(run('five of '), run('five', '<w:i/>')))
          x.ed.setTracking(tracking)
          x.ed.input.lastSel = { a: { pa, o }, f: { pa, o } }
          x.ed.toggle('b')
          x.ed.setFont('Georgia')
          if (all) x.all('five', 'ten')
          else x.one('five', 'ten')
          const looks = (y: typeof x) => y.every().flatMap((r) => (r.t === 'text' ? [[r.text, !!r.s.b, !!r.s.i, r.s.font === 'Georgia', r.tc?.k]] : []))
          expect(looks(x).filter(([, b, , font]) => b || font)).toEqual([])
          expect(looks(x).filter(([text]) => String(text).includes('ten')).length).toBeGreaterThan(0)
          x.ed.undo()
          expect(x.text().join('|').replace(/\[|\]|del /g, '')).toContain('five of')
        }
    })

  test('where the matches are, among objects, deletions at the ends and moved text', () => {
    const t = (text: string, k?: 'ins' | 'del') => ({ t: 'text', text, s: {}, ...(k ? { tc: { k } } : {}) }) as Inline
    const img = { t: 'img', target: '', w: 1, h: 1 } as Inline
    expect(findLive([t('xx', 'del'), t('ab'), t('y', 'del'), t('ab', 'ins'), img, t('a'), { ...img, tc: { k: 'del' } } as Inline, t('b'), t('ab', 'del')], 'AB', 9)).toEqual([[2, 4], [5, 7], [8, 11]])
    expect(findLive([t('ab', 'del')], 'ab', 9)).toEqual([])
    expect(findLive([], 'ab', 9)).toEqual([])
    expect(findLive([t('a'), t('-', 'del'), t('bab')], 'ab', 1)).toEqual([[0, 3]])
  })
})
