/**
 * LibreOffice up to 6.0 gives each part its content type by name, the relationships parts too, and has no
 * `<Default Extension="rels">`: a relationships part that an edit adds to such a file gets a type with the save
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, zipSync } from 'fflate'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { packageProblems, unzipBlob, type Unzipped } from './package-closed'

const TYPES = '[Content_Types].xml'
const RELS = '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
const sample = (name: string) => unzipBlob(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/${name}`)))
const list = (z: Unzipped) => strFromU8(z[TYPES])
const blob = (z: Unzipped) => new Blob([zipSync(z) as Uint8Array<ArrayBuffer>])

/** the package with its types as LibreOffice wrote them: an `Override` for every part, no `Default` */
function byName(z: Unzipped): Unzipped {
  const said = (tag: string, key: string) => new Map([...list(z).matchAll(new RegExp(`<${tag}\\b[^>]*>`, 'g'))].map(([m]) => [new RegExp(`${key}="([^"]*)"`).exec(m)![1].toLowerCase(), /ContentType="([^"]*)"/.exec(m)![1]]))
  const [names, exts] = [said('Override', 'PartName'), said('Default', 'Extension')]
  const parts = Object.keys(z).filter((p) => p !== TYPES && !p.endsWith('/'))
  const all = parts.map((p) => `<Override PartName="/${p}" ContentType="${names.get(`/${p.toLowerCase()}`) ?? exts.get(p.split('.').pop()!.toLowerCase())}"/>`)
  return { ...z, [TYPES]: strToU8(`<?xml version="1.0" encoding="UTF-8"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${all.join('')}</Types>`) }
}

async function open(z: Unzipped, name: string) {
  const engine = new Engine(() => undefined)
  await engine.open(blob(z), { name })
  const call = (method: string, ...args: unknown[]) => engine.call(method as never, args as never) as Promise<any>
  return { call, save: async () => unzipBlob((await call('save')) as Blob) }
}

test('a slide that is duplicated, added and undone', async () => {
  const z = byName(await sample('sample.pptx'))
  expect(packageProblems(z)).toEqual([])
  const d = await open(z, 'a.pptx')
  // (a file nobody edited is as it was)
  expect(list(await d.save())).toBe(list(z))
  await d.call('pptx.slides', { op: 'duplicate', index: 1 })
  const saved = await d.save()
  expect(saved['ppt/slides/_rels/slide6.xml.rels']).toBeDefined()
  expect(packageProblems(saved, z)).toEqual([])
  expect(list(saved).split(RELS)).toHaveLength(2)
  // what was there is there still, and is said once
  expect(list(saved).replace(RELS, '').replace(/<Override PartName="\/ppt\/slides\/slide6.xml"[^>]*>/, '')).toBe(list(z))
  await d.call('pptx.slides', { op: 'add', after: 0 })
  expect(packageProblems(await d.save(), z)).toEqual([])
  await d.call('pptx.undo', false)
  await d.call('pptx.undo', false)
  expect(packageProblems(await d.save(), z)).toEqual([])
  // saved again from its own file it stays the same
  const again = await open(saved, 'a.pptx')
  await again.call('pptx.slides', { op: 'duplicate', index: 1 })
  expect(list(await again.save()).split(RELS)).toHaveLength(2)
})

test('the first comment of a sheet', async () => {
  const z = byName(await sample('sample.xlsx'))
  const d = await open(z, 'a.xlsx')
  const id = '{0F9B2C64-1111-4222-8333-444455556666}'
  await d.call('xlsx.comment', id, { id, author: { name: 'Ann' }, time: '2026-01-01T00:00:00Z', text: 'why', at: { sheet: 'xl/worksheets/sheet1.xml', r: 1, c: 1 } })
  const saved = await d.save()
  expect(saved['xl/worksheets/_rels/sheet1.xml.rels']).toBeDefined()
  expect(packageProblems(saved, z)).toEqual([])
})

test('any part of any package; one that says a type already is left alone', async () => {
  const edited = async (z: Unzipped, part?: string) => {
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob(z))))
    if (part) await pkg.addRel(part, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', 'https://example.com/', true)
    else pkg.setPart('word/styles.xml', (await pkg.text('word/styles.xml')) + ' ')
    return unzipBlob(await pkg.save('application/zip'))
  }
  const z = await sample('sample.docx')
  expect(packageProblems(await edited(byName(z), 'word/styles.xml'))).toEqual([])
  // (no relationships part added, or one that has its type by the extension)
  expect(list(await edited(byName(z)))).toBe(list(byName(z)))
  expect(list(await edited(byName(z), 'word/document.xml'))).toBe(list(byName(z)))
  expect(list(await edited(z, 'word/styles.xml'))).toBe(list(z))
})
