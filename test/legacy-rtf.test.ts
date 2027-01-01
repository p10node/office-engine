import { describe, expect, setSystemTime, test } from 'bun:test'
import { deflateSync } from 'node:zlib'
import type { Block, DocxMeta, Inline, Paragraph, Table } from '../src/core/docx/types'
import { rtfToDocx } from '../src/core/legacy/rtf'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { crc32 } from '../src/core/zipwrite'

/** each character one byte (RTF is 7-bit text with \'hh escapes; 8-bit bytes for code page tests) */
const bytes = (s: string) => Uint8Array.from(s, (c) => c.charCodeAt(0) & 0xff)

const FONTS = String.raw`{\fonttbl{\f0\froman\fcharset0 Times New Roman;}{\f1\fswiss\fcharset0 Arial;}{\f2\fnil\fcharset2 Symbol;}{\f3\fnil\fcharset128 MS Mincho;}}`
const COLORS = String.raw`{\colortbl;\red255\green0\blue0;\red0\green0\blue255;\red255\green255\blue0;\red200\green200\blue200;}`
/** an RTF document around a body (and extra header tables) */
const doc = (body: string, head = '') => String.raw`{\rtf1\ansi\ansicpg1252\deff0` + FONTS + COLORS + head + '\n' + body + '}'

async function open(rtf: string | Uint8Array) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(new Blob([typeof rtf === 'string' ? bytes(rtf) : (rtf as Uint8Array<ArrayBuffer>)]), { name: 'doc.rtf' })
  await engine.call('docx.start', [])
  const done = events.find((e) => e.event === 'docx:done')?.data
  if (done?.error) throw new Error(done.error)
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  const meta: DocxMeta = events.filter((e) => e.event === 'docx:meta').at(-1)?.data
  return { info, blocks, meta, paras: blocks.filter((b): b is Paragraph => b.t === 'p'), tables: blocks.filter((b): b is Table => b.t === 'tbl') }
}

/** a part of the converted package */
async function part(rtf: string | Uint8Array, name = 'word/document.xml'): Promise<string> {
  const zip = await ZipArchive.open(new BlobSource(await rtfToDocx(typeof rtf === 'string' ? bytes(rtf) : rtf)))
  return zip.has(name) ? new TextDecoder().decode(await zip.bytes(name)) : ''
}

async function names(rtf: string | Uint8Array): Promise<string[]> {
  const zip = await ZipArchive.open(new BlobSource(await rtfToDocx(typeof rtf === 'string' ? bytes(rtf) : rtf)))
  return zip.list().map((e) => e.name)
}

const textOf = (p: Paragraph) =>
  p.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'field' ? `{${r.kind}}` : r.t === 'ref' ? `[${r.text}]` : r.t === 'img' ? '<img>' : '')).join('')
const texts = (paras: Paragraph[]) => paras.map(textOf)
const runs = (p: Paragraph) => p.runs.filter((r): r is Extract<Inline, { t: 'text' }> => r.t === 'text')
const run = (p: Paragraph, text: string) => runs(p).find((r) => r.text === text)!
const cellText = (t: Table, r: number, c: number) => t.rows[r].cells[c].blocks.map((b) => (b.t === 'p' ? textOf(b) : '<table>')).join('|')

/** a PNG of w × h pixels */
function png(w: number, h: number): Uint8Array {
  const chunk = (type: string, data: Uint8Array) => {
    const body = new Uint8Array(4 + data.length)
    body.set(bytes(type))
    body.set(data, 4)
    const out = new Uint8Array(12 + data.length)
    new DataView(out.buffer).setUint32(0, data.length)
    out.set(body, 4)
    new DataView(out.buffer).setUint32(8 + data.length, crc32(body))
    return out
  }
  const ihdr = new Uint8Array(13)
  new DataView(ihdr.buffer).setUint32(0, w)
  new DataView(ihdr.buffer).setUint32(4, h)
  ihdr.set([8, 2, 0, 0, 0], 8)
  const raw = new Uint8Array(h * (1 + w * 3)).fill(0x80)
  const parts = [Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a), chunk('IHDR', ihdr), chunk('IDAT', new Uint8Array(deflateSync(raw))), chunk('IEND', new Uint8Array())]
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0))
  let k = 0
  for (const p of parts) {
    out.set(p, k)
    k += p.length
  }
  return out
}
const hex = (b: Uint8Array) => Buffer.from(b).toString('hex').replace(/(.{64})/g, '$1\n')
/** a 24-bit DIB (BITMAPINFOHEADER + pixels) of w × h */
function dib(w: number, h: number): Uint8Array {
  const row = Math.ceil((w * 3) / 4) * 4
  const b = new Uint8Array(40 + row * h)
  const v = new DataView(b.buffer)
  v.setUint32(0, 40, true)
  v.setInt32(4, w, true)
  v.setInt32(8, h, true)
  v.setUint16(12, 1, true)
  v.setUint16(14, 24, true)
  v.setUint32(20, row * h, true)
  return b
}

describe('RTF tokenizer', () => {
  test('control words with parameters, control symbols, hex bytes', async () => {
    const { paras } = await open(doc(String.raw`\pard\fi-360\li720 caf\'e9 \{braces\} back\\slash and\~space\par`))
    expect(textOf(paras[0])).toBe('caf\u00e9 {braces} back\\slash and\u00a0space')
    expect(paras[0].ps.indFirst).toBe(-18)
    expect(paras[0].ps.indL).toBe(36)
  })

  test('\\u with \\uc skip counts, also inherited by nested groups', async () => {
    const { paras } = await open(doc(String.raw`\pard\uc2 A\u8364\'80\'80 B{\u8212\'97\'97 C}\uc1 \u8220?x\u-10179 ?\u-8704 ?\par`))
    expect(textOf(paras[0])).toBe('A\u20ac B\u2014 C\u201cx\ud83d\ude00')
  })

  test('\\bin data, ignorable and ignored destinations are skipped', async () => {
    const { paras } = await open(
      doc(String.raw`\pard A{\*\unknowndest hidden {nested} text}B\bin3 x}yC{\info{\title Title}{\author Me}}D{\*\generator Writer;}E{\xe index}F\par`),
    )
    expect(textOf(paras[0])).toBe('ABCDEF')
  })

  test('deep nesting, unbalanced and truncated files are read without failing', async () => {
    const deep = await open(doc('\\pard ' + '{'.repeat(5000) + 'deep' + '}'.repeat(5000) + ' end\\par'))
    expect(textOf(deep.paras[0])).toBe(' end')
    const truncated = await open(String.raw`{\rtf1\ansi abc {\b def`)
    expect(textOf(truncated.paras[0])).toBe('abc def')
    expect(run(truncated.paras[0], 'def').s.b).toBe(true)
    const extra = await open(String.raw`{\rtf1 one\par}}} two\par}`)
    expect(texts(extra.paras)).toEqual(['one'])
  })

  test('files that are not RTF are rejected', async () => {
    await expect(rtfToDocx(bytes('hello world'))).rejects.toThrow('Not an RTF file')
    await expect(rtfToDocx(bytes('{\\x1 nope}'))).rejects.toThrow('Not an RTF file')
  })
})

describe('code pages', () => {
  test('\\ansicpg', async () => {
    const { paras } = await open(String.raw`{\rtf1\ansi\ansicpg1251 \'cf\'f0\'e8\'e2\'e5\'f2\par}`)
    expect(textOf(paras[0])).toBe('Привет')
  })

  test('double-byte characters whose second byte is an escaped backslash or brace', async () => {
    const { paras } = await open(
      doc(String.raw`\pard\f3 \'83\\\'83t\'83g \'95\\ \'83\{\'83\}\par \'82\'a0\\ a\\b \{c\}\par\f0 \'e9\\ \{d\}\par`),
    )
    expect(texts(paras)).toEqual(['ソフト 表 ボマ', 'あ\\ a\\b {c}', 'é\\ {d}'])
  })

  test('font charsets: double-byte Shift-JIS, symbol fonts', async () => {
    const { paras } = await open(doc(String.raw`\pard\f3 \'82\'a0\'82\'a2\f0  abc \f2\'b7\par`))
    // the Symbol bullet (byte B7) is kept, as the bullet it is
    expect(textOf(paras[0])).toBe('あい abc •')
  })

  test('\\mac and \\pc', async () => {
    expect(textOf((await open(String.raw`{\rtf1\mac \'8e\'87\par}`)).paras[0])).toBe('éá')
    expect(textOf((await open(String.raw`{\rtf1\pc \'82\'f1\par}`)).paras[0])).toBe('é±')
  })
})

const STYLES = String.raw`{\stylesheet{\ql\sa120\f0\fs24 Normal;}{\s1\ql\sb240\keepn\b\f1\fs32\cf2\sbasedon0\snext0\outlinelevel0 heading 1;}{\s2\qc\i\fs28\sbasedon0\snext0 My Title,Alias;}{\*\cs10\additive Default Paragraph Font;}{\*\cs15\additive\ul\cf2\sbasedon10 Hyperlink;}{\*\ts11\tsrowd Normal Table;}}`

describe('styles', () => {
  test('stylesheet entries become Word styles: built-in ids, basedOn / next, complete definitions', async () => {
    const styles = await part(doc(String.raw`\pard\s1\ql\sb240\keepn\outlinelevel0\b\f1\fs32\cf2 Title\par`, STYLES), 'word/styles.xml')
    expect(styles).toContain('<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>')
    expect(styles).toMatch(/w:styleId="Heading1"><w:name w:val="heading 1"\/><w:basedOn w:val="Normal"\/><w:next w:val="Normal"\/>/)
    // an entry states the style in full: "spacing after" left out of heading 1 is 0, not Normal's 120
    expect(styles).toMatch(/w:styleId="Heading1">.*<w:spacing w:before="240" w:after="0"/)
    expect(styles).toContain('w:styleId="MyTitle"><w:name w:val="My Title"/>')
    expect(styles).toMatch(/w:type="character" w:styleId="Hyperlink">.*<w:color w:val="0000FF"\/><w:u w:val="single"\/>/)
    expect(styles).not.toContain('Normal Table')
  })

  test('paragraphs and runs are written as their difference from their style', async () => {
    const rtf = doc(
      String.raw`\pard\s1\ql\sb240\keepn\outlinelevel0\b\f1\fs32\cf2 Bold heading {\b0 plain part}\par` +
        String.raw`\pard\plain\s1\ql\sb240\keepn\outlinelevel0\f1\fs32\cf2 Heading without bold\par` +
        String.raw`\pard\plain\ql\sa120 Body {\cs15\ul\cf2 styled} text\par`,
      STYLES,
    )
    const xml = await part(rtf)
    expect(xml).toContain('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">Bold heading </w:t></w:r>')
    expect(xml).toContain('<w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">styled</w:t>')
    const { paras, meta } = await open(rtf)
    expect(paras.map((p) => p.sid)).toEqual(['Heading1', 'Heading1', 'Normal'])
    expect(run(paras[0], 'Bold heading ').s.b).toBe(true)
    expect(run(paras[0], 'plain part').s.b).toBe(false)
    // \plain left bold out: the style's bold is turned off
    expect(run(paras[1], 'Heading without bold').s.b).toBe(false)
    expect(run(paras[1], 'Heading without bold').s.color).toBe('#0000ff')
    expect(run(paras[2], 'styled').s).toMatchObject({ u: 'single', color: '#0000ff' })
    expect(paras[0].ps).toMatchObject({ before: 12, after: 0, keepNext: true, outline: 0 })
    expect(meta.styles!.find((s) => s.id === 'Heading1')?.canon).toBe('h1')
  })
})

describe('character formatting', () => {
  test('bold, italic, underlines, strike, caps, size, font, colors, highlight, position, hidden, spacing', async () => {
    const { paras } = await open(
      doc(
        String.raw`\pard {\b b}{\i i}{\ul u}{\uldb d}{\ulwave w}{\ul\ulnone n}{\strike s}{\striked1 ds}{\caps c}{\scaps sc}{\fs40 big}{\f1 arial}` +
          String.raw`{\cf1 red}{\highlight3 hl}{\cb4 shade}{\chcbpat1 shd2}{\super sup}{\sub sub}{\up6 up}{\v hidden}{\expndtw20 wide}{\b\i\plain plain}\par`,
      ),
    )
    const p = paras[0]
    expect(textOf(p)).not.toContain('hidden')
    expect(run(p, 'b').s.b).toBe(true)
    expect(run(p, 'i').s.i).toBe(true)
    expect(run(p, 'u').s.u).toBe('single')
    expect(run(p, 'd').s.u).toBe('double')
    expect(run(p, 'w').s.u).toBe('wave')
    expect(run(p, 'n').s.u ?? 'none').toBe('none')
    expect(run(p, 's').s.strike).toBe(true)
    expect(run(p, 'ds').s.dstrike).toBe(true)
    expect(run(p, 'c').s.caps).toBe(true)
    expect(run(p, 'sc').s.smallCaps).toBe(true)
    expect(run(p, 'big').s.sz).toBe(20)
    expect(run(p, 'arial').s.font).toContain('Arial')
    expect(run(p, 'red').s.color).toBe('#ff0000')
    expect(run(p, 'hl').s.hl).toBe('#ffff00')
    expect(run(p, 'shade').s.shd).toBe('#c8c8c8')
    expect(run(p, 'shd2').s.shd).toBe('#ff0000')
    expect(run(p, 'sup').s.va).toBe('sup')
    expect(run(p, 'sub').s.va).toBe('sub')
    expect(run(p, 'wide').s.spacing).toBe(1)
    // (the same for East Asian text and complex scripts)
    const times = expect.stringContaining('Times New Roman')
    expect(run(p, 'plain').s).toEqual({ font: times, fontEa: times, fontCs: times, sz: 12, szCs: 12 })
    const xml = await part(doc(String.raw`\pard {\up6 up}{\dn4 down}{\v hidden}{\outl o}\par`))
    expect(xml).toContain('<w:position w:val="6"/>')
    expect(xml).toContain('<w:position w:val="-4"/>')
    expect(xml).toContain('<w:vanish/>')
    expect(xml).toContain('<w:outline/>')
  })
})

describe('text and its encoding', () => {
  /** text as its bytes in a double-byte code page, one character a byte (found by decoding every pair) */
  function dbcs(text: string, label: string): string {
    const d = new TextDecoder(label)
    const map = new Map<string, string>()
    for (let a = 0x81; a < 0xff; a++)
      for (let b = 0x40; b < 0xff; b++) {
        const c = d.decode(Uint8Array.of(a, b))
        if (c.length === 1 && c !== '\ufffd' && !map.has(c)) map.set(c, String.fromCharCode(a, b))
      }
    return [...text].map((c) => (c.charCodeAt(0) < 0x80 ? c : map.get(c)!)).join('')
  }
  const mincho = (body: string, cp = 932, charset = 128) =>
    String.raw`{\rtf1\ansi\ansicpg${cp}\deff0{\fonttbl{\f0\fcharset${charset} MS Mincho;}}` + '\n' + body + '}'

  test('double-byte text written as raw bytes, its second byte a backslash or a brace (#676)', async () => {
    const t = (s: string) => dbcs(s, 'shift_jis')
    const body = String.raw`\pard ` + t('五十万円') + String.raw`\par` + '\n' + t('予算表') + String.raw`\par` + '\n' + t('マツモト') + String.raw`\par` + '\n' + String.raw`End\par`
    const { paras } = await open(mincho(body))
    expect(texts(paras)).toEqual(['五十万円', '予算表', 'マツモト', 'End'])
    // at the end of a group, before a control word and in a group that is skipped
    const more = await open(mincho(String.raw`{\info{\title ${t('予算表マ')}}}\pard {\b ${t('ボ')}}{${t('表')}}\tab ${t('総務表')}\par ${t('表')}A\par End\par`))
    expect(texts(more.paras).join('|')).toContain('ボ表\t総務表')
    expect(texts(more.paras).at(-1)).toBe('End')
    expect(more.blocks.length).toBe(3)
    // the only such character of a file, before \par
    expect(texts((await open(mincho(String.raw`\pard ${t('一覧表')}\par End\par`))).paras)).toEqual(['一覧表', 'End'])
  })

  test('raw double-byte text in the Chinese and Korean code pages (#676)', async () => {
    for (const [cp, charset, label, word] of [[936, 134, 'gbk', '運乗俓'], [950, 136, 'big5', '許功蓋'], [949, 129, 'euc-kr', '예산표']] as const) {
      const { paras } = await open(mincho(String.raw`\pard ${dbcs(word, label)}\par End\par`, cp, charset))
      expect(texts(paras)).toEqual([word, 'End'])
    }
  })

  test('a file that escapes the second byte of raw double-byte characters reads as before (#676)', async () => {
    const t = (s: string) => dbcs(s, 'shift_jis').replace(/[\\{}]/g, '\\$&')
    const body = String.raw`\pard ` + t('予算表') + String.raw`\par ` + t('マツモト') + String.raw`\par {\b ` + t('ボマ') + String.raw`}{` + t('表') + String.raw`}A\par ` + t('表') + String.raw`par\par`
    const { paras } = await open(mincho(body))
    expect(texts(paras)).toEqual(['予算表', 'マツモト', 'ボマ表A', '表par'])
    expect(run(paras[2], 'ボマ').s.b).toBe(true)
  })

  test('Western text beside double-byte text of each way of writing it (#676)', async () => {
    const head = String.raw`{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fcharset0 A;}{\f1\fcharset128 MS Mincho;}}` + '\n'
    // ソ (83 5C) and 表 (95 5C): all in hex; a hex lead with an escaped trail; raw, the trail escaped; raw
    const ways = [
      [String.raw`\'83\'5c`, String.raw`\'95\'5c`],
      [String.raw`\'83\\`, String.raw`\'95\\`],
      ['\x83\\\\', '\x95\\\\'],
      ['\x83\\', '\x95\\'],
    ]
    const western = [['caf\xe9', 'café'], ['\x93Hi\x94', '\u201cHi\u201d'], ['{caf\xe9}', 'café'], [String.raw`{d` + '\xe9' + String.raw`j}a`, 'déja']]
    for (const [so, hyo] of ways)
      for (const [raw, want] of western) {
        const rtf = head + String.raw`\f1 ` + so + hyo + String.raw`\par \f0 ` + raw + String.raw`\par}`
        expect(texts((await open(rtf)).paras)).toEqual(['ソ表', want])
      }
    // raw Western bytes in the Japanese font itself do not undo an escaped trail
    expect(texts((await open(head + String.raw`\f1 ` + '\x83\\\\' + String.raw`\par caf` + '\xe9' + String.raw`\par}`)).paras)[0]).toBe('ソ')
  })

  test('the alphabet of a font that only its name tells (#809)', async () => {
    const rtf = String.raw`{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0 Arial;}{\f1 Arial Cyr;}{\f2 Arial CE;}{\f3 Arial Greek;}{\f4 Arial (Vietnamese);}{\f5 Arial Tur;}{\f6 Arial Baltic;}{\f7\fcharset0 Plain CE;}}
\f1 \'cf\'f0\'e8\'e2\'e5\'f2\par
\f2 \'9fr\'f3d\'b3o\par
\f3 \'cd\'e1\'df\par
\f4 \'d0\'f5n mua\par
\f5 \'fd\'fe\par
\f6 \'f0\'fe\par
\f7 \'b3\par}`
    const { paras } = await open(rtf)
    expect(texts(paras)).toEqual(['Привет', 'źródło', 'Ναί', 'Đơn mua', 'ış', 'šž', '³'])
    const xml = await part(rtf)
    expect(xml).not.toMatch(/Arial (Cyr|CE|Greek|Tur|Baltic|\(Viet)/)
    // (a font that states its character set keeps its name)
    expect(xml).toContain('Plain CE')
  })

  test('U+2028 is a line break and U+2029 ends the paragraph (#302)', async () => {
    const rtf = doc(String.raw`\pard line one\uc0\u8232 line two\u8233 next\par`)
    const { paras } = await open(rtf)
    expect(texts(paras)).toEqual(['line one\nline two', 'next'])
    expect(await part(rtf)).toContain('<w:br/>')
  })

  test('plain text named .rtf opens as a document (#878)', async () => {
    const events: { event: string; data: any }[] = []
    const engine = new Engine((event, data) => events.push({ event, data }))
    const info = await engine.open(new Blob([bytes('Price list\r\n\r\nPrinter 120\r\nPaper 15\r\n')]), { name: 'list.rtf' })
    expect(info.kind).toBe('docx')
  })
})

describe('fields that show no result of their own', () => {
  const mincho = String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0\fcharset128 MS Mincho;}{\f1\fcharset2 Wingdings;}}`
  const ruby = String.raw`{\field{\*\fldinst EQ \\* jc2 \\* "Font:MS Mincho" \\* hps10 \\o\\ad(\\s\\up 9(\u12392?\u12358?\u12365?\u12423?\u12358?),\u26481?\u20140?)}{\fldrslt }}`
  const plain = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')

  test('a phonetic guide: the word and its reading (#677)', async () => {
    const rtf = mincho + ruby + String.raw`\u12399?\par}`
    const { paras } = await open(rtf)
    expect(textOf(paras[0])).toBe('[東京]は')
    const xml = await part(rtf)
    expect(xml).toContain('<w:rubyPr><w:rubyAlign w:val="distributeSpace"/><w:hps w:val="10"/><w:hpsRaise w:val="18"/><w:hpsBaseText w:val="24"/><w:lid w:val="ja-JP"/></w:rubyPr>')
    expect(xml).toMatch(/<w:rt>.*とうきょう.*<\/w:rt><w:rubyBase>.*東京.*<\/w:rubyBase>/)
    // a parenthesis and a comma in the text, written with a backslash; another EQ field keeps its result
    const odd = await open(mincho + String.raw`{\field{\*\fldinst EQ \\o\\ad(\\s\\up 9(a\\)\\,b),c\\(d)}{\fldrslt }} {\field{\*\fldinst EQ \\f(1,2)}{\fldrslt half}}\par}`)
    expect(textOf(odd.paras[0])).toBe('[c(d] half')
  })

  test('GOTOBUTTON and MACROBUTTON show the end of their instruction (#804)', async () => {
    const toc = doc(
      String.raw`Overview\tab {\field{\*\fldinst GOTOBUTTON _Toc1 {\field{\*\fldinst PAGEREF _Toc1}{\fldrslt 3}}}}\par` +
        String.raw` Methods\tab {\field{\*\fldinst GOTOBUTTON _Toc2 {\field{\*\fldinst PAGEREF _Toc2}{\fldrslt 12}}}}{\fldrslt }\par` +
        String.raw` {\field{\*\fldinst MACROBUTTON NoMacro {\b [Click here]}}}\par`,
    )
    const { paras } = await open(toc)
    expect(texts(paras)).toEqual(['Overview\t3', 'Methods\t12', '[Click here]'])
    expect(run(paras[2], '[Click here]').s.b).toBe(true)
    expect(await part(toc)).toContain('<w:hyperlink w:anchor="_Toc2"')
  })

  test('SYMBOL, form fields, \\chdate and \\chtime (#304)', async () => {
    const rtf =
      mincho +
      String.raw`Sign: {\field{\*\fldinst SYMBOL 252 \\f "Wingdings" \\s 12}{\fldrslt\f1\fs24}} done\par` +
      String.raw` Box: {\field{\*\fldinst FORMCHECKBOX {\*\formfield{\fftype1\ffres25{\*\ffdefres1}}}}{\fldrslt }} {\field{\*\fldinst FORMCHECKBOX {\*\formfield{\fftype1\ffres0\ffdefres1}}}{\fldrslt }}\par` +
      String.raw` {\field{\*\fldinst FORMDROPDOWN {\*\formfield{\fftype2\ffres1{\*\ffl Red}{\*\ffl Green}}}}{\fldrslt }} {\field{\*\fldinst FORMTEXT {\*\formfield{\fftype0{\*\ffdeftext x}}}}{\fldrslt typed}}\par` +
      String.raw` Sum {\field{\*\fldinst SYMBOL 177 \\f "Arial"}} {\field{\*\fldinst SYMBOL 8721 \\u}{\fldrslt }}\par` +
      '}'
    const { paras } = await open(rtf)
    expect(textOf(paras[1])).toBe('Box: ☒ ☐')
    expect(textOf(paras[2])).toBe('Green typed')
    const xml = await part(rtf)
    expect(xml).toContain('<w:sym w:font="Wingdings" w:char="F0FC"/>')
    expect(xml).toContain('<w:sym w:font="Arial" w:char="00B1"/>')
    expect(xml).toContain('<w:sym w:font="Arial" w:char="2211"/>'.replace('Arial', 'MS Mincho'))
  })

  test('\\chdate and \\chtime show the date the file says it was changed, whatever the clock says (#304)', async () => {
    const at = (k: string, y: number, h: number) => '{\\' + k + String.raw`\yr${y}\mo3\dy7\hr${h}\min5}`
    const of = (info: string) => doc(String.raw`\pard Date: {\chdate} time {\chtime}.\par`, info && String.raw`{\info{\title T}${info}}`)
    const rtf = of(at('creatim', 2001, 1) + at('revtim', 2003, 9) + at('printim', 2002, 2))
    const made = async (year: number) => {
      setSystemTime(new Date(year, 5, 15, year % 24))
      try {
        return new Uint8Array(await (await rtfToDocx(bytes(rtf))).arrayBuffer())
      } finally {
        setSystemTime()
      }
    }
    expect(await made(2031)).toEqual(await made(2044))
    expect(plain(await part(rtf))).toBe('Date: 2003-03-07 time 09:05.')
    expect(await part(rtf)).toContain('w:instr=" DATE \\@ &quot;yyyy-MM-dd&quot; "')
    expect(plain(await part(of(at('creatim', 2001, 1) + at('printim', 2002, 2))))).toBe('Date: 2002-03-07 time 02:05.')
    expect(plain(await part(of(at('creatim', 2001, 1))))).toBe('Date: 2001-03-07 time 01:05.')
    // no date in the file: a field without a result, which shows nothing until a word processor fills it in
    const none = of('')
    expect(await part(none)).toContain('<w:fldSimple w:instr=" TIME \\@ &quot;HH:mm&quot; "/>')
    expect(textOf((await open(none)).paras[0])).toBe('Date:  time .')
  })

  test('a metafile picture without a bitmap is kept, to be shown as a placeholder (#304)', async () => {
    const wmf = Uint8Array.of(1, 0, 9, 0, 0, 3, 12, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0)
    const emf = new Uint8Array(108)
    const v = new DataView(emf.buffer)
    for (const [at, n] of [[0, 1], [4, 88], [40, 0x464d4520], [88, 14], [92, 20]]) v.setUint32(at, n, true)
    const size = String.raw`\picwgoal1440\pichgoal720 `
    const rtf = doc(String.raw`\pard Logo: {\pict\wmetafile8${size}${hex(wmf)}} and {\*\shppict{\pict\emfblip${size}${hex(emf)}}} end\par`)
    const media = async (x: string) => (await names(x)).filter((n) => n.startsWith('word/media/')).sort()
    expect(await media(rtf)).toEqual(['word/media/image1.wmf', 'word/media/image2.emf'])
    const { paras } = await open(rtf)
    expect(paras[0].runs.filter((r) => r.t === 'img')).toHaveLength(2)
    const zip = await ZipArchive.open(new BlobSource(await rtfToDocx(bytes(rtf))))
    // (the header that says how large a Windows metafile is)
    expect([...(await zip.bytes('word/media/image1.wmf')).slice(0, 4)]).toEqual([0xd7, 0xcd, 0xc6, 0x9a])
    // with what \nonshppict gives: a bitmap is shown instead, a second metafile is not another picture
    const both = (other: string, data: Uint8Array) =>
      doc(String.raw`\pard {\*\shppict{\pict\emfblip${size}${hex(emf)}}}{\nonshppict{\pict${other}${size}${hex(data)}}}\par`)
    expect(await media(both(String.raw`\pngblip`, png(2, 2)))).toEqual(['word/media/image1.png'])
    expect(await media(both(String.raw`\wmetafile8`, wmf))).toEqual(['word/media/image1.emf'])
    expect((await part(both(String.raw`\wmetafile8`, wmf))).match(/<w:drawing>/g)).toHaveLength(1)
  })
})

describe('sections, numbers, styles and sides', () => {
  const level = (nfc: number, text = String.raw`\'02\'00.;`) => String.raw`{\listlevel\levelnfc${nfc}\leveljc0\levelfollow0\levelstartat1{\leveltext${text}}{\levelnumbers\'01;}\fi-360\li720}`
  const list = (ls: number, over = String.raw`\listoverridecount0`) =>
    String.raw`{\*\listtable{\list\listtemplateid1${level(0)}\listid1}}{\*\listoverridetable{\listoverride\listid1${over}\ls${ls}}}`

  test('section words in a header leave the section as it is (#674)', async () => {
    const rtf = doc(
      String.raw`\paperw11906\paperh16838\sectd\titlepg\pard First page\par\sect\sectd\lndscpsxn\pgwsxn16838\pghsxn11906\cols2\colsx708` +
        String.raw`{\headerr\pard Page {\field{\*\fldinst PAGE}{\fldrslt 2}}\sectd\ltrsect\linex0\endnhere\cols3\pgwsxn5000\par}` +
        String.raw`{\footnote\sectd\cols4 n}\pard Wide part\par`,
    )
    const xml = await part(rtf)
    expect(xml).toMatch(/<w:titlePg\/>.*<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>.*<w:cols w:num="2" w:space="708"\/>/)
  })

  test('a heading that names no list has no number, whatever its style says (#675)', async () => {
    const rtf = doc(
      String.raw`\pard\s1\outlinelevel0 Foreword\par\pard\s1\ls1\ilvl0\outlinelevel0\fi-360\li720 Overview\par` +
        String.raw`\pard\s1\ls1\ilvl0\outlinelevel0\fi-360\li720 Methods\par\pard\s1\outlinelevel0 Conclusion\par`,
      String.raw`{\stylesheet{\s0 Normal;}{\s1\ls1\ilvl0\outlinelevel0\sbasedon0\fi-360\li720 heading 1;}}` + list(1),
    )
    const { paras } = await open(rtf)
    expect(paras.map((p) => p.marker?.text)).toEqual([undefined, '1.', '2.', undefined])
    // and none of the list's indent
    expect(paras.map((p) => p.ps.indL ?? 0)).toEqual([0, 36, 36, 0])
  })

  test('the list with the number 0 (#875)', async () => {
    const body = String.raw`\pard\ls0\ilvl0\fi-360\li720 Red\par\pard\ls0\ilvl0\fi-360\li720 Green\par`
    const { paras } = await open(doc(body, list(0)))
    expect(paras.map((p) => p.marker?.text)).toEqual(['1.', '2.'])
    // beside a list 1 and a \pn list, each keeps a number of its own; a style may name it
    const three = doc(
      body + String.raw`\pard\s2\ls0 Styled\par\pard\ls1 one\par\pard{\*\pn\pnlvlblt}dot\par`,
      String.raw`{\stylesheet{\s2\ls0 Item;}}{\*\listtable{\list${level(0)}\listid1}{\list${level(4)}\listid2}}{\*\listoverridetable{\listoverride\listid1\ls0}{\listoverride\listid2\ls1}}`,
    )
    expect((await open(three)).paras.map((p) => p.marker?.text)).toEqual(['1.', '2.', '3.', 'a.', '•'])
    const numbering = await part(three, 'word/numbering.xml')
    const ids = [...numbering.matchAll(/<w:num w:numId="(\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(ids.length)
    expect(ids).not.toContain('0')
    // not defined: no list, as before
    expect((await open(doc(body))).paras.map((p) => p.marker)).toEqual([undefined, undefined])
  })

  test('the number kinds of Asian lists (#807)', async () => {
    const want = ['ideographDigital', 'japaneseCounting', 'aiueo', 'iroha', 'decimalFullWidth', 'decimalHalfWidth', 'japaneseLegal', 'japaneseDigitalTenThousand', 'decimalEnclosedCircle', 'decimalFullWidth2', 'aiueoFullWidth', 'irohaFullWidth']
    const levels = (from: number) => want.slice(from, from + 6).map((_, k) => level(10 + from + k)).join('')
    const head = String.raw`{\*\listtable{\list${levels(0)}\listid1}{\list${levels(6)}\listid2}}{\*\listoverridetable{\listoverride\listid1\ls1}{\listoverride\listid2\ls2}}`
    const xml = await part(doc(String.raw`\pard\ls1 a\par`, head), 'word/numbering.xml')
    expect([...xml.matchAll(/<w:numFmt w:val="(\w+)"/g)].map((m) => m[1])).toEqual(want)
  })

  test('a list override with a level of its own (#808)', async () => {
    const body = String.raw`\pard\ls1\ilvl0 Red\par\pard\ls1\ilvl0 Green\par`
    const own = level(4, String.raw`\'02\'00);`)
    const format = list(1, String.raw`\listoverridecount1{\lfolevel\listoverrideformat1${own}}`)
    const { paras } = await open(doc(body, format))
    expect(paras.map((p) => p.marker?.text)).toEqual(['a)', 'b)'])
    // a level of its own without a start of its own does not start again
    expect(await part(doc(body, format), 'word/numbering.xml')).not.toContain('startOverride')
    const both = list(1, String.raw`\listoverridecount1{\lfolevel\listoverrideformat1\listoverridestartat${own.replace('levelstartat1', 'levelstartat3')}}`)
    expect((await open(doc(body, both))).paras.map((p) => p.marker?.text)).toEqual(['c)', 'd)'])
  })

  test('styles of LibreOffice give what they are based on (#812)', async () => {
    const styles = String.raw`{\stylesheet{\s0\sl360\slmult1\f1\fs28 Normal;}{\s1\sbasedon0\snext1\keepn\b heading 1;}{\s2\sbasedon1\b0\i Sub;}}`
    const body = String.raw`\pard\plain\s1\keepn\b Head\par\pard\plain\s2\i sub\par\pard\plain\s1\b\fs40 big\par`
    const lo = styles + String.raw`{\*\generator LibreOffice/25.8;}`
    const { paras } = await open(doc(body, lo))
    expect(run(paras[0], 'Head').s).toMatchObject({ b: true, sz: 14, font: expect.stringContaining('Arial') })
    expect(paras[0].ps.line).toBe(1.5)
    expect(run(paras[1], 'sub').s).toMatchObject({ i: true, sz: 14 })
    expect(run(paras[1], 'sub').s.b).toBeFalsy()
    expect(run(paras[2], 'big').s.sz).toBe(20)
    const xml = await part(doc(body, lo), 'word/styles.xml')
    const h1 = /<w:style [^>]*w:styleId="Heading1">.*?<\/w:style>/.exec(xml)![0]
    // the heading states only what is its own, so a change of Normal reaches it
    expect(h1).not.toMatch(/w:rFonts|w:sz |w:line=/)
    expect(await part(doc(body, lo))).not.toMatch(/<w:sz w:val="24"\/>|<w:rFonts/)
    // Word writes each style in full: what an entry leaves out is the default, not the parent's value
    const word = await open(doc(body, styles))
    expect(run(word.paras[0], 'Head').s.sz).toBe(12)
  })

  test('the sides of right-to-left paragraphs (#679)', async () => {
    const rtf = doc(String.raw`{\pard\rtlpar\qr a\par}{\pard\rtlpar\ql b\par}{\pard\rtlpar c\par}{\pard\rtlpar\qc d\par}{\pard\qr e\par}`)
    const xml = await part(rtf)
    const jc = [...xml.matchAll(/<w:p>(.*?)<\/w:p>/g)].map((m) => /<w:jc w:val="(\w+)"\/>/.exec(m[1])?.[1])
    expect(jc).toEqual([undefined, 'right', undefined, 'center', 'right'])
    // against a style: the side the paragraph states holds, whatever the style's direction
    const styled = doc(String.raw`\pard\s1\rtlpar\ql x\par\pard\s1\qr y\par\pard\s2\rtlpar\qr z\par`, String.raw`{\stylesheet{\s1\rtlpar\qr A;}{\s2\qr B;}}`)
    const again = [...(await part(styled)).matchAll(/<w:p>(.*?)<\/w:p>/g)].map((m) => /<w:jc w:val="(\w+)"\/>/.exec(m[1])?.[1])
    expect(again).toEqual(['right', 'right', 'left'])
  })
})

describe('notes, languages and tracked changes', () => {
  test('a note with a mark of its own is not numbered (#678)', async () => {
    const rtf = doc(
      String.raw`\pard\plain Price{\super *{\footnote \pard\plain {\super *} Without tax.}} and delivery{\super \chftn {\footnote \pard\plain {\super \chftn } Two days.}}.\par` +
        String.raw`\pard A{\footnote \pard\plain\chftn  marked inside only} m{\super 2}{\footnote \pard\plain no mark here}\chftn{\footnote plain} z{\footnote none}\par`,
    )
    const xml = await part(rtf)
    const refs = [...xml.matchAll(/<w:footnoteReference[^>]*\/>(<w:t[^>]*>[^<]*<\/w:t>)?/g)].map((m) => m[0])
    // only the first: the other notes have \chftn, or nothing that says their mark
    expect(refs.map((r) => r.includes('customMarkFollows'))).toEqual([true, false, false, false, false, false])
    expect(refs[0]).toBe('<w:footnoteReference w:customMarkFollows="1" w:id="1"/><w:t xml:space="preserve">*</w:t>')
    // the mark is the note's now, and written once
    expect(xml.match(/>\*<\/w:t>/g)).toHaveLength(1)
    // as shown: a mark takes no number
    expect(texts((await open(rtf)).paras)).toEqual(['Price[]* and delivery[1].', 'A[2] m2[3][4] z[5]'])
  })

  test('a superscript before a note is its mark only where the note begins with it (#678)', async () => {
    const shown = async (body: string) => texts((await open(doc(String.raw`\pard ` + body + String.raw`\par`))).paras)
    expect(await shown(String.raw`E=mc{\super 2}{\footnote 2019 study}`)).toEqual(['E=mc2[1]'])
    expect(await shown(String.raw`x{\super a}{\footnote about} y{\super 2}{\footnote 20 items}`)).toEqual(['xa[1] y2[2]'])
    // the note's own copy of the mark, in superscript or not
    for (const copy of [String.raw`{\super *} see`, '* see', '*see']) expect(await shown(String.raw`x{\super *}{\footnote ` + copy + '}')).toEqual(['x[]*'])
    expect(await shown(String.raw`x{\super 2}{\footnote 2 see}`)).toEqual(['x[]2'])
  })

  test('\\ftnalt after a picture and a link in a note: they are the endnote\u2019s', async () => {
    const rtf = doc(String.raw`\pard a{\super\chftn}{\footnote r:id="rId1" {\pict\pngblip ${hex(png(2, 2))}}\ftnalt {\field{\*\fldinst HYPERLINK "http://x/"}{\fldrslt link}}}b{\super\chftn}{\footnote\chftn  {\pict\pngblip ${hex(png(1, 1))}}}\par`)
    const zip = await ZipArchive.open(new BlobSource(await rtfToDocx(bytes(rtf))))
    const rels = async (n: string) => [...(await zip.text(`word/_rels/${n}.xml.rels`)).matchAll(/Id="(rId\d+)"[^>]*Target="([^"]*)"/g)].map((m) => [m[1], m[2]])
    const xml = await zip.text('word/endnotes.xml')
    expect(await rels('endnotes')).toEqual([['rId1', 'media/image1.png'], ['rId2', 'http://x/']])
    expect(xml).toContain('r:embed="rId1"')
    expect(xml).toContain('<w:hyperlink r:id="rId2"')
    // text that looks like a relationship is left alone
    expect(xml).toContain('r:id="rId1" </w:t>')
  })

  test('the number format and first number of notes (#797)', async () => {
    const rtf = doc(
      String.raw`\pard Bonjour{\super\chftn}{\footnote\pard\plain{\super\chftn} one}\par\pard Guten Tag{\super\chftn}{\footnote\ftnalt\pard\plain{\super\chftn} two}\par`,
      String.raw`\ftnnalc\ftnstart3\ftnrstpg\aftnnar`,
    )
    const { paras } = await open(rtf)
    expect(texts(paras)).toEqual(['Bonjour[c]', 'Guten Tag[1]'])
    const xml = await part(rtf)
    expect(xml).toContain('<w:sectPr><w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numStart w:val="3"/><w:numRestart w:val="eachPage"/></w:footnotePr><w:endnotePr><w:numFmt w:val="decimal"/></w:endnotePr><w:pgSz')
    expect(await part(rtf, 'word/settings.xml')).toContain('<w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numStart w:val="3"/><w:numRestart w:val="eachPage"/><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
    // a section's own, over the document's; Word's defaults are not written
    const own = await part(doc(String.raw`\ftnnar\aftnnrlc\ftnstart1\sectd\sftnnruc\sftnstart2 a\par\sect\sectd b\par`))
    expect(own.match(/<w:footnotePr>.*?<\/w:footnotePr>/g)).toEqual(['<w:footnotePr><w:numFmt w:val="upperRoman"/><w:numStart w:val="2"/></w:footnotePr>'])
    expect(own).not.toContain('endnotePr')
  })

  test('the language of text (#797)', async () => {
    const rtf = doc(String.raw`\pard\plain\lang1036 Bonjour\par\pard\plain\lang1031 Tag\par\pard\plain plain\par\pard\plain\lang1024\noproof\langnp1036 np\lang1033\langfe1041  ja\par`, String.raw`\deflang1033`)
    const xml = await part(rtf)
    expect([...xml.matchAll(/<w:r>(?:<w:rPr>(?:(?!<\/w:rPr>).)*?<w:lang ([^/]*)\/><\/w:rPr>)?<w:t[^>]*>([^<]*)/g)].map((m) => [m[2], m[1]])).toEqual<(string | undefined)[][]>([
      ['Bonjour', 'w:val="fr-FR"'],
      ['Tag', 'w:val="de-DE"'],
      ['plain', undefined],
      ['np', 'w:val="fr-FR"'],
      [' ja', 'w:val="en-US" w:eastAsia="ja-JP"'],
    ])
    expect(await part(rtf, 'word/styles.xml')).toContain('<w:lang w:val="en-US"/></w:rPr></w:rPrDefault>')
  })

  test('tracked notes and pictures are marked as changes (#811)', async () => {
    const rtf = doc(
      String.raw`\pard Price{\deleted\revauthdel1 old}{\deleted\revauthdel1{\super\chftn}{\footnote\pard\plain{\super\chftn} Deleted note.}} end{\revised\revauth1{\super\chftn}{\footnote\pard\plain{\super\chftn} New note.}}` +
        String.raw`{\deleted\revauthdel1{\pict\pngblip ${hex(png(2, 2))}}\chdate\chpgn}\par`,
      String.raw`{\*\revtbl{Unknown;}{Alice;}}`,
    )
    const xml = await part(rtf)
    expect(xml).toMatch(/<w:del w:id="\d+" w:author="Alice"><w:r><w:rPr>(?:(?!<\/w:del>).)*<w:footnoteReference w:id="1"\/>/)
    expect(xml).toMatch(/<w:ins w:id="\d+" w:author="Alice"><w:r>(?:(?!<\/w:ins>).)*<w:footnoteReference w:id="2"\/>/)
    expect(xml).toMatch(/<w:del [^>]*><w:r><w:drawing>/)
    expect(xml).toMatch(/<w:fldSimple [^>]*><w:del [^>]*><w:r>(<w:rPr>.*?<\/w:rPr>)?<w:delText/)
    // the placeholder of a page number too
    expect(xml).toContain('<w:delText>1</w:delText>')
    const ids = [...xml.matchAll(/<w:(?:ins|del) w:id="(\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(ids.length)
  })
})

describe('tables, columns and borders', () => {
  const row = String.raw`\trowd\cellx2000\cellx4000\cellx8000` + '\n'

  test('a paragraph without \\intbl inside a row stays in its cell (#805)', async () => {
    const rtf = doc(row + String.raw`\pard\intbl Item\cell Price\cell Note\cell\row ` + row + String.raw`\pard\intbl Printer\cell 120\cell \pard Tax included\par \pard\intbl Three days\cell\row \pard End\par`)
    const { tables, paras } = await open(rtf)
    expect(tables).toHaveLength(1)
    expect(cellText(tables[0], 1, 2)).toBe('Tax included|Three days')
    expect(texts(paras)).toEqual(['End'])
    // the last paragraph of the cell, and one after the last cell
    const last = await open(doc(row + String.raw`\pard\intbl a\cell b\cell \pard c\par\cell\row `))
    expect([0, 1, 2].map((k) => cellText(last.tables[0], 0, k))).toEqual(['a', 'b', 'c'])
    const after = await open(doc(row + String.raw`\pard\intbl a\cell b\cell c\cell \pard d\par\row `))
    expect(after.tables[0].rows[0].cells).toHaveLength(3)
    expect(cellText(after.tables[0], 0, 2)).toBe('c|d')
    // a row the file never ends: what follows stays after the table
    const cut = await open(doc(row + String.raw`\pard\intbl a\cell b\cell \pard one\par two\par`))
    expect(cut.tables[0].rows[0].cells).toHaveLength(2)
    expect(texts(cut.paras).slice(0, 2)).toEqual(['one', 'two'])
  })

  test('cells that all end at the same place share the width of the table (#806)', async () => {
    const grid = async (def: string, head = '') => {
      const xml = await part(doc(head + def + String.raw`\pard\intbl a\cell b\cell\row \pard End\par`))
      return [...xml.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map((m) => Number(m[1]))
    }
    expect(await grid(String.raw`\trowd\trwWidth8000\trftsWidth3\clftsWidth1\clwWidth0\cellx0\clftsWidth1\clwWidth0\cellx0`)).toEqual([4000, 4000])
    expect(await grid(String.raw`\trowd\trwWidth8000\trftsWidth3\clftsWidth3\clwWidth2000\cellx0\cellx0`)).toEqual([2000, 6000])
    // half of the text width (8640); no width of its own: the whole of it
    expect(await grid(String.raw`\trowd\trwWidth2500\trftsWidth2\cellx0\clftsWidth2\clwWidth1250\cellx0`)).toEqual([3240, 1080])
    expect(await grid(String.raw`\trowd\cellx0\cellx0`)).toEqual([4320, 4320])
    // one bad edge among good ones is what it was
    expect(await grid(String.raw`\trowd\trwWidth8000\trftsWidth3\cellx3000\cellx2000`)).toEqual([3000, 15])
  })

  test('columns of different widths (#798)', async () => {
    const xml = await part(doc(String.raw`\sectd\cols2\colno1\colw2000\colsr720\colno2\colw6640 \pard Margin\column Text\par\sect\sectd\cols2 even\par`))
    expect(xml).toContain('<w:cols w:num="2" w:equalWidth="0"><w:col w:w="2000" w:space="720"/><w:col w:w="6640"/></w:cols>')
    expect(xml).toContain('<w:cols w:num="2" w:space="720"/>')
  })

  test('diagonal lines in cells (#877)', async () => {
    const xml = await part(doc(String.raw`\trowd\cldglu\brdrs\brdrw10\cellx2000\cldgll\brdrs\brdrw10\cellx4000\cellx6000 \pard\intbl A\cell B\cell C\cell\row \pard End\par`))
    const cells = [...xml.matchAll(/<w:tc>.*?<\/w:tc>/g)].map((m) => /<w:tcBorders>(.*?)<\/w:tcBorders>/.exec(m[0])?.[1])
    expect(cells[0]).toBe('<w:tl2br w:val="single" w:sz="4" w:space="0" w:color="auto"/>')
    expect(cells[1]).toBe('<w:tr2bl w:val="single" w:sz="4" w:space="0" w:color="auto"/>')
    expect(cells[2]).toBeUndefined()
  })

  test('borders around characters and emphasis marks (#876)', async () => {
    const xml = await part(doc(String.raw`\pard {\chbrdr\brdrs\brdrw10 boxed{\brdrdb\brdrw30 twice} still} and {\accdot dotted}{\acccomma c}\plain\brdrw40 no\par`))
    const r = (text: string) => new RegExp(`<w:r>(?:<w:rPr>((?:(?!</w:rPr>).)*)</w:rPr>)?<w:t[^>]*>${text}</w:t>`).exec(xml)![1] ?? ''
    const one = '<w:bdr w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
    expect(r('boxed')).toContain(one)
    expect(r(' still')).toContain(one)
    expect(r('twice')).toContain('<w:bdr w:val="double" w:sz="12"')
    expect(r(' and ')).not.toContain('w:bdr')
    expect(r('dotted')).toContain('<w:em w:val="dot"/>')
    expect(r('c')).toContain('<w:em w:val="comma"/>')
    expect(r('no')).not.toMatch(/w:bdr|w:em/)
  })
})

describe('groups that are not written as they should be', () => {
  const picture = () => String.raw`{\pict\pngblip ${hex(png(2, 2))}}`

  test('\\ftnalt after a picture in a note: the picture stays with its note', async () => {
    const rtf = doc(String.raw`\pard a{\super\chftn}{\footnote ${picture()}\ftnalt\chftn  end}\par`)
    const zip = await ZipArchive.open(new BlobSource(await rtfToDocx(bytes(rtf))))
    expect(await zip.text('word/endnotes.xml')).toContain('<w:endnoteRef/>')
    expect(await zip.text('word/_rels/endnotes.xml.rels')).toContain('media/image1.png')
    expect(zip.has('word/footnotes.xml')).toBe(false)
  })

  test('a destination word without a group of its own does not lose the note around it', async () => {
    for (const word of [String.raw`\*\bkmkstart k`, String.raw`\*\unknowndest x`, String.raw`\xe x`]) {
      const rtf = doc(String.raw`\pard a{\super\chftn}{\footnote\chftn  kept ${word}} after\par`)
      expect(await part(rtf, 'word/footnotes.xml')).toContain('kept')
      expect(texts((await open(rtf)).paras)).toEqual(['a[1] after'])
    }
  })
})

describe('paragraph formatting', () => {
  test('alignment, indents, spacing, line spacing, keep, page break before', async () => {
    const { paras } = await open(
      doc(
        String.raw`\pard\qc centered\par\pard\qr right\par\pard\qj\li720\ri360\fi360 justified\par` +
          String.raw`\pard\sb240\sa120\sl360\slmult1 spaced\par\pard\sl-300 exact\par\pard\sl300 least\par\pard\keepn\pagebb broken\par`,
      ),
    )
    expect(paras.map((p) => p.ps.align)).toEqual(['center', 'right', 'justify', undefined, undefined, undefined, undefined])
    expect(paras[2].ps).toMatchObject({ indL: 36, indR: 18, indFirst: 18 })
    expect(paras[3].ps).toMatchObject({ before: 12, after: 6, line: 1.5, lineRule: 'auto' })
    expect(paras[4].ps).toMatchObject({ line: 15, lineRule: 'exact' })
    expect(paras[5].ps).toMatchObject({ line: 15, lineRule: 'atLeast' })
    expect(paras[6].ps.keepNext).toBe(true)
    expect(paras[6].pb).toBe(true)
  })

  test('tabs, borders and shading', async () => {
    const rtf = doc(String.raw`\pard\tqr\tldot\tx9000\tqc\tx4000\tx1000 a\tab b\par\pard\brdrt\brdrs\brdrw15\brdrcf1\brsp40\brdrb\brdrdb\box\brdrdot\cbpat3 boxed\par\pard\cfpat1\shading5000 half\par`)
    const xml = await part(rtf)
    expect(xml).toContain('<w:tabs><w:tab w:val="left" w:pos="1000"/><w:tab w:val="center" w:pos="4000"/><w:tab w:val="right" w:leader="dot" w:pos="9000"/></w:tabs>')
    const { paras } = await open(rtf)
    expect(textOf(paras[0])).toBe('a\tb')
    expect(paras[1].ps.bTop).toMatchObject({ style: 'dotted' })
    expect(paras[1].ps.bLeft).toMatchObject({ style: 'dotted' })
    expect(paras[1].ps.shd).toBe('#ffff00')
    // 50% red pattern over white
    expect(paras[2].ps.shd).toBe('#ff8080')
  })

  test('line, page and column breaks, tabs and special characters', async () => {
    const rtf = doc(String.raw`\pard one\line two\page three\column four\tab five\emdash\endash\bullet\lquote\rquote\ldblquote\rdblquote soft\-hyphen non\_breaking\par`)
    expect(await part(rtf)).toContain('<w:br w:type="column"/>')
    const { paras } = await open(rtf)
    expect(texts(paras)).toEqual(['one\ntwo', 'three', 'four\tfive\u2014\u2013\u2022\u2018\u2019\u201c\u201dsoft\u00adhyphen non\u2011breaking'])
    expect(paras[1].pb).toBe(true)
    expect(paras[1].br?.col).toBeUndefined()
    // (a column break starts the next column)
    expect([paras[2].pb, paras[2].br?.col]).toEqual([true, true])
  })
})

const LISTS = String.raw`{\*\listtable{\list\listtemplateid1\listhybrid{\listlevel\levelnfc0\leveljc0\levelfollow0\levelstartat1{\leveltext\'02\'00.;}{\levelnumbers\'01;}\fi-360\li720}{\listlevel\levelnfc4\leveljc0\levelfollow0\levelstartat1{\leveltext\'03(\'01);}{\levelnumbers\'02;}\fi-360\li1440}\listid10}{\list\listtemplateid2{\listlevel\levelnfc23\leveljc0\levelfollow0\levelstartat1{\leveltext\'01\u-3913 ?;}{\levelnumbers;}\f2\fi-360\li720}\listid20}}{\*\listoverridetable{\listoverride\listid10\listoverridecount0\ls1}{\listoverride\listid20\listoverridecount0\ls2}{\listoverride\listid10\listoverridecount1{\lfolevel\listoverridestartat\levelstartat5}\ls3}}`

describe('Unicode separators', () => {
  test('a line separator breaks the line, a paragraph separator ends the paragraph', async () => {
    const rtf = doc(String.raw`\pard\uc0 line one\uc0\u8232 line two\uc0\u8233 next\par{\uc1\u8232 ?}x\par`)
    const { paras } = await open(rtf)
    expect(texts(paras)).toEqual(['line one\nline two', 'next', '\nx'])
    expect(await part(rtf)).toContain('<w:t xml:space="preserve">line one</w:t><w:br/><w:t xml:space="preserve">line two</w:t>')
  })
})

describe('lists', () => {
  test('list tables and overrides', async () => {
    const { paras } = await open(
      doc(
        String.raw`\pard\ls1\ilvl0\fi-360\li720{\listtext 1.\tab}one\par\pard\ls1\ilvl1{\listtext (a)\tab}sub\par\pard\ls1\ilvl0 two\par` +
          String.raw`\pard\ls2{\listtext\f2 \'b7\tab}bullet\par\pard\ls3 restarted\par\pard plain\par`,
        LISTS,
      ),
    )
    expect(texts(paras)).toEqual(['one', 'sub', 'two', 'bullet', 'restarted', 'plain'])
    expect(paras.map((p) => p.marker?.text)).toEqual(['1.', '(a)', '2.', '•', '5.', undefined])
    expect(paras[0].ps).toMatchObject({ indL: 36, indFirst: -18 })
    expect(paras[1].ps).toMatchObject({ indL: 72, indFirst: -18 })
    expect(paras[3].lst).toBe('bullet')
    const numbering = await part(doc('\\pard\\ls1 x\\par', LISTS), 'word/numbering.xml')
    expect(numbering).toContain('<w:lvlText w:val="%1."/>')
    expect(numbering).toContain('<w:lvlText w:val="(%2)"/>')
    expect(numbering).toContain('<w:num w:numId="3"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride></w:num>')
  })

  test('legacy \\pn numbering (Word 95, WordPad)', async () => {
    const { paras } = await open(
      doc(
        String.raw`{\pntext\f2\'b7\tab}{\*\pn\pnlvlblt\pnf2\pnindent0{\pntxtb\'b7}}\fi-360\li720 bullet\par` +
          String.raw`\pard{\pntext 1.\tab}{\*\pn\pnlvlbody\pndec\pnstart1{\pntxta .}}\fi-360\li720 first\par` +
          String.raw`{\pntext 2.\tab}{\*\pn\pnlvlbody\pndec\pnstart1{\pntxta .}}second\par` +
          String.raw`{\*\pn\pnlvlcont}continued\par\pard plain\par`,
      ),
    )
    expect(texts(paras)).toEqual(['bullet', 'first', 'second', 'continued', 'plain'])
    expect(paras.map((p) => p.marker?.text)).toEqual(['•', '1.', '2.', undefined, undefined])
  })
})

describe('tables', () => {
  test('cell widths, row position, borders, shading, header rows, heights', async () => {
    const { tables } = await open(
      doc(
        String.raw`\trowd\trgaph108\trleft-108\trhdr\trrh400\clbrdrt\brdrs\brdrw10\clbrdrb\brdrdb\clcbpat3\cellx2000\clvertalc\clbrdrl\brdrs\brdrcf1\cellx5000` +
          String.raw`\pard\intbl Head A\cell Head B\cell\row\trowd\trgaph108\trleft-108\trrh-300\cellx2000\cellx5000\pard\intbl a\cell b\cell\row\pard after\par`,
      ),
    )
    const t = tables[0]
    expect(t.cols).toEqual([105.4, 150])
    expect(t.indL).toBe(-5.4)
    expect(t.rows[0]).toMatchObject({ header: true, h: 20, exact: false })
    expect(t.rows[1]).toMatchObject({ h: 15, exact: true })
    expect(cellText(t, 0, 0)).toBe('Head A')
    expect(cellText(t, 1, 1)).toBe('b')
    const c = t.rows[0].cells[0]
    expect(c.shd).toBe('#ffff00')
    expect(c.borders.t).toBe('0.5pt solid #000000')
    // (no width said: half a point for each of its three parts)
    expect(c.borders.b).toBe('1.5pt double #000000')
    expect(t.rows[0].cells[1].borders.l).toBe('0.5pt solid #ff0000')
    expect(t.rows[0].cells[1].vAlign).toBe('middle')
    expect(t.rows[0].cells[0].pad).toEqual([0, 5.4, 0, 5.4])
  })

  test('horizontal and vertical merges', async () => {
    const { tables } = await open(
      doc(
        String.raw`\trowd\clmgf\cellx1000\clmrg\cellx2000\clvmgf\cellx3000\pard\intbl wide\cell\cell tall\cell\row` +
          String.raw`\trowd\cellx1000\cellx2000\clvmrg\cellx3000\pard\intbl a\cell b\cell\cell\row`,
      ),
    )
    const t = tables[0]
    expect(t.rows[0].cells.map((c) => [c.colSpan, c.rowSpan])).toEqual([[2, 1], [1, 2]])
    expect(t.rows[1].cells.length).toBe(2)
    expect(cellText(t, 0, 0)).toBe('wide')
    expect(cellText(t, 0, 1)).toBe('tall')
  })

  test('rows without a definition of their own repeat the last one (Word 97)', async () => {
    const { tables, paras } = await open(doc(String.raw`\trowd\cellx1000\cellx2000\pard\intbl a\cell b\cell\row\intbl c\cell d\cell\row\pard after\par`))
    expect(tables[0].rows.length).toBe(2)
    expect(cellText(tables[0], 1, 1)).toBe('d')
    expect(texts(paras)).toEqual(['after'])
  })

  test('rows with differing cells share a grid', async () => {
    const { tables } = await open(doc(String.raw`\trowd\cellx1000\cellx3000\pard\intbl a\cell b\cell\row\trowd\cellx2000\cellx3000\pard\intbl c\cell d\cell\row\pard\par`))
    const t = tables[0]
    expect(t.cols).toEqual([50, 50, 50])
    expect(t.rows[0].cells.map((c) => c.colSpan)).toEqual([1, 2])
    expect(t.rows[1].cells.map((c) => c.colSpan)).toEqual([2, 1])
  })

  test('nested tables', async () => {
    const { tables } = await open(
      doc(
        String.raw`\trowd\cellx4000\cellx6000\pard\intbl\itap1 outer\par` +
          String.raw`\pard\intbl\itap2 inner a\nestcell inner b\nestcell{\*\nesttableprops\trowd\cellx1000\cellx2000\nestrow}{\nonesttables\par}` +
          String.raw`\pard\intbl\itap1 below\cell right\cell{\trowd\cellx4000\cellx6000\row}\pard\itap0 after\par`,
      ),
    )
    const t = tables[0]
    expect(t.cols).toEqual([200, 100])
    expect(cellText(t, 0, 0)).toBe('outer|<table>|below')
    const inner = t.rows[0].cells[0].blocks[1] as Table
    expect(inner.cols).toEqual([50, 50])
    expect(cellText(inner, 0, 1)).toBe('inner b')
    expect(cellText(t, 0, 1)).toBe('right')
  })

  test('a paragraph closed before \\cell does not leave an empty one (pandoc)', async () => {
    const { tables } = await open(doc(String.raw`{\trowd\trgaph120\cellx2000\cellx4000\trkeep\intbl{{\pard\intbl a\par}\cell}{{\pard\intbl b\par}\cell}\intbl\row}`))
    expect(tables[0].rows[0].cells.map((c) => c.blocks.length)).toEqual([1, 1])
  })
})

describe('sections, headers and footers', () => {
  test('page size, margins, landscape, columns', async () => {
    const { meta } = await open(doc(String.raw`\paperw11906\paperh16838\margl1134\margr850\margt1440\margb720\landscape\sectd\cols2\colsx360 text\par`))
    expect(meta.page).toMatchObject({ w: 841.9, h: 595.3, ml: 56.7, mr: 42.5, mt: 72, mb: 36, cols: 2, colGap: 18 })
  })

  test('sections: breaks, their own page setup', async () => {
    const { blocks } = await open(doc(String.raw`\sectd\pgwsxn12240\pghsxn15840 one\sect\sectd\sbknone\lndscpsxn\pgwsxn15840\pghsxn12240 two\par`))
    const sect = blocks.filter((b) => b.t === 'sect')
    expect(sect.length).toBe(1)
    expect(sect[0]).toMatchObject({ page: { w: 612, h: 792 } })
    const xml = await part(doc(String.raw`\sectd one\sect\sectd\sbknone\lndscpsxn\pgwsxn15840\pghsxn12240 two\par`))
    expect(xml).toContain('<w:type w:val="continuous"/><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>')
  })

  test('headers and footers, first page, page number fields', async () => {
    const rtf = doc(
      String.raw`\sectd\titlepg{\header\pard\qc Report header\par}{\footer\pard Page {\field{\*\fldinst PAGE}{\fldrslt 1}} of {\field{\*\fldinst NUMPAGES}{\fldrslt 3}} \chpgn\par}{\headerf\pard First page\par}\pard body\par`,
    )
    const { meta } = await open(rtf)
    expect(meta.titlePg).toBe(true)
    expect(textOf(meta.header![0] as Paragraph)).toBe('Report header')
    expect(textOf(meta.footer![0] as Paragraph)).toBe('Page {PAGE} of {NUMPAGES} {PAGE}')
    expect(textOf(meta.firstHeader![0] as Paragraph)).toBe('First page')
    expect(meta.firstFooter).toBeUndefined()
    const files = await names(rtf)
    expect(files).toContain('word/header1.xml')
    expect(files).toContain('word/footer1.xml')
  })

  test('the default tab width of the file is the default tab stop of the document', async () => {
    expect((await open(doc(String.raw`\deftab420 a\tab b\par`))).meta.tab).toBe(21)
    expect((await open(doc(String.raw`a\tab b\par`))).meta.tab).toBe(36)
  })

  test('left / right headers of facing pages', async () => {
    const rtf = doc(String.raw`\facingp\sectd{\headerl\pard Left\par}{\headerr\pard Right\par} body\par`)
    const xml = await part(rtf)
    expect(xml).toMatch(/<w:headerReference w:type="default" r:id="rId\d+"\/><w:headerReference w:type="even" r:id="rId\d+"\/>/)
    expect(await part(rtf, 'word/settings.xml')).toContain('<w:evenAndOddHeaders/>')
    expect(textOf((await open(rtf)).meta.header![0] as Paragraph)).toBe('Right')
  })
})

describe('notes, fields, bookmarks', () => {
  test('footnotes and endnotes', async () => {
    const rtf = doc(String.raw`\pard Text{\super\chftn}{\footnote\pard\plain{\super\chftn} The note.}\par More{\super\chftn}{\footnote\ftnalt\pard{\super\chftn} End note {\field{\*\fldinst HYPERLINK "https://example.com/end"}{\fldrslt link}}.}\par`)
    const { paras } = await open(rtf)
    expect(texts(paras)).toEqual(['Text[1]', 'More[i]'])
    const notes = await part(rtf, 'word/footnotes.xml')
    expect(notes).toContain('<w:footnote w:type="separator" w:id="-1">')
    expect(notes).toMatch(/<w:footnote w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"\/><\/w:rPr><w:footnoteRef\/><\/w:r><w:r><w:t xml:space="preserve"> The note.<\/w:t>/)
    expect(await part(rtf, 'word/endnotes.xml')).toContain('End note ')
    // links and pictures of a note are relationships of its own part
    expect(await part(rtf, 'word/_rels/endnotes.xml.rels')).toContain('Target="https://example.com/end"')
    expect(await part(rtf)).toContain('<w:endnoteReference w:id="1"/>')
    expect(await part(rtf, 'word/settings.xml')).toContain('<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
  })

  test('fields: links (external and to a bookmark), page numbers, other results kept', async () => {
    const rtf = doc(
      String.raw`\pard{\*\bkmkstart target}Target{\*\bkmkend target} {\field{\*\fldinst {HYPERLINK "https://example.com/a?b=1"}}{\fldrslt {\ul site}}} ` +
        String.raw`{\field{\*\fldinst HYPERLINK \\l "target"}{\fldrslt back}} {\field{\*\fldinst DATE \\@ "yyyy"}{\fldrslt 2026}} {\field{\*\fldinst PAGE \\* MERGEFORMAT}{\fldrslt 4}}\par`,
    )
    const { paras } = await open(rtf)
    const p = paras[0]
    expect(textOf(p)).toBe('Target site back 2026 {PAGE}')
    expect(run(p, 'site').href).toBe('https://example.com/a?b=1')
    expect(run(p, 'back').href).toBe('#target')
    const xml = await part(rtf)
    expect(xml).toMatch(/<w:bookmarkStart w:id="(\d+)" w:name="target"\/>.*<w:bookmarkEnd w:id="\1"\/>/)
    expect(xml).toContain('<w:fldSimple w:instr=" PAGE \\* MERGEFORMAT ">')
  })
})

describe('pictures', () => {
  test('PNG as hex: goal size, scale, cropping', async () => {
    const data = hex(png(4, 2))
    const rtf = doc(String.raw`\pard{\pict\pngblip\picw4\pich2\picwgoal1440\pichgoal720\picscalex50\picscaley200 ` + data + String.raw`}{\pict\pngblip\picw4\pich2 ` + data + `}\\par`)
    const { paras } = await open(rtf)
    const imgs = paras[0].runs.filter((r) => r.t === 'img')
    expect(imgs.map((r) => [r.w, r.h])).toEqual([[36, 72], [3, 1.5]])
    // the same picture is stored once
    expect((await names(rtf)).filter((n) => n.startsWith('word/media/'))).toEqual(['word/media/image1.png'])
    const crop = await part(doc(String.raw`\pard{\pict\pngblip\picwgoal1440\pichgoal720\piccropl360\piccropr360 ` + data + '}\\par'))
    expect(crop).toContain('<a:srcRect l="25000" t="0" r="25000" b="0"/>')
    expect(crop).toContain('<wp:extent cx="457200" cy="457200"/>')
  })

  test('binary JPEG data (\\bin), bitmaps (DIB → BMP), a metafile wrapping one bitmap', async () => {
    const jpeg = Uint8Array.of(0xff, 0xd8, 0xff, 0xc0, 0, 17, 8, 0, 20, 0, 30, 3, 1, 0x22, 0, 2, 0x11, 1, 3, 0x11, 1, 0xff, 0xd9)
    const head = bytes(doc('\\pard{\\pict\\jpegblip\\bin' + jpeg.length + ' ').slice(0, -1))
    const tail = bytes(String.raw`}{\pict\dibitmap0\picwgoal300\pichgoal300 ` + hex(dib(2, 2)) + '}\\par}')
    const rtf = new Uint8Array(head.length + jpeg.length + tail.length)
    rtf.set(head)
    rtf.set(jpeg, head.length)
    rtf.set(tail, head.length + jpeg.length)
    const { paras } = await open(rtf)
    const imgs = paras[0].runs.filter((r) => r.t === 'img')
    expect(imgs.map((r) => [r.w, r.h])).toEqual([[22.5, 15], [15, 15]])
    const files = await names(rtf)
    expect(files).toContain('word/media/image1.jpg')
    expect(files).toContain('word/media/image2.bmp')
    // a WMF that only draws a bitmap (META_STRETCHDIB)
    const bmp = dib(3, 1)
    const recWords = 3 + 11 + bmp.length / 2
    const wmf = new Uint8Array(18 + recWords * 2 + 6)
    const v = new DataView(wmf.buffer)
    v.setUint16(0, 1, true)
    v.setUint16(2, 9, true)
    v.setUint16(4, 0x300, true)
    v.setUint32(18, recWords, true)
    v.setUint16(22, 0x0f43, true)
    wmf.set(bmp, 18 + 6 + 22)
    v.setUint32(18 + recWords * 2, 3, true)
    const meta = await names(doc(String.raw`\pard{\pict\wmetafile8\picwgoal600\pichgoal200 ` + hex(wmf) + '}\\par'))
    expect(meta).toContain('word/media/image1.bmp')
  })

  test('\\shppict is preferred to \\nonshppict, which is used when the first is a metafile', async () => {
    const a = hex(png(1, 1))
    const b = hex(png(2, 2))
    const both = await open(doc(String.raw`\pard{\*\shppict{\pict\pngblip\picwgoal200\pichgoal200 ` + a + String.raw`}}{\nonshppict{\pict\pngblip\picwgoal400\pichgoal400 ` + b + '}}\\par'))
    expect(both.paras[0].runs.filter((r) => r.t === 'img').map((r) => r.w)).toEqual([10])
    const emf = await open(doc(String.raw`\pard{\*\shppict{\pict\emfblip 0100000000}}{\nonshppict{\pict\pngblip\picwgoal400\pichgoal400 ` + b + '}}\\par'))
    expect(emf.paras[0].runs.filter((r) => r.t === 'img').map((r) => r.w)).toEqual([20])
    const wmf = await open(doc(String.raw`\pard{\pict\wmetafile8 0100090000035500000000000000}\par`))
    expect(wmf.paras[0].runs.filter((r) => r.t === 'img')).toEqual([])
  })

  test('floating pictures and text boxes (\\shp)', async () => {
    const rtf = doc(
      String.raw`\pard before{\shp{\*\shpinst\shpleft100\shptop200\shpright1540\shpbottom920\shpbxcolumn\shpbypara\shpwr2{\sp{\sn shapeType}{\sv 75}}{\sp{\sn pib}{\sv {\pict\pngblip ` +
        hex(png(2, 1)) +
        String.raw`}}}}{\shprslt fallback}} after{\shp{\*\shpinst\shpleft0\shptop0\shpright2880\shpbottom1440{\sp{\sn fillColor}{\sv 255}}{\shptxt\pard boxed text\par}}{\shprslt\pard fallback\par}}\par`,
    )
    const { paras } = await open(rtf)
    const p = paras[0]
    expect(textOf(p)).toBe('before<img> after')
    expect(p.runs.find((r) => r.t === 'img')).toMatchObject({ w: 72, h: 36 })
    const box = p.runs.find((r) => r.t === 'box')!
    expect(box).toMatchObject({ w: 144, h: 72, fill: '#ff0000' })
    expect(textOf((box as { blocks: Block[] }).blocks[0] as Paragraph)).toBe('boxed text')
    expect(await part(rtf)).toContain('<wp:positionH relativeFrom="column"><wp:posOffset>63500</wp:posOffset></wp:positionH>')
  })
})

/** 2016-01-29 18:50 as an RTF date (minutes, hours, day, month, years since 1900 in bit fields; Friday) */
const DTTM = (50 | (18 << 6) | (29 << 11) | (1 << 16) | (116 << 20) | (5 << 29)) >>> 0

describe('tracked changes', () => {
  test('\\revised and \\deleted become w:ins / w:del with their author and date', async () => {
    const rtf = doc(String.raw`\pard keep {\revised\revauth1\revdttm${DTTM} added}{\deleted\revauthdel2 removed} end\par`, String.raw`{\*\revtbl {Unknown;}{Ann Author;}{Bob Reviewer;}}`)
    const xml = await part(rtf)
    expect(xml).toMatch(/<w:ins w:id="\d+" w:author="Ann Author" w:date="2016-01-29T18:50:00Z"><w:r><w:t xml:space="preserve">added<\/w:t><\/w:r><\/w:ins>/)
    expect(xml).toMatch(/<w:del w:id="\d+" w:author="Bob Reviewer"><w:r><w:delText xml:space="preserve">removed<\/w:delText><\/w:r><\/w:del>/)
    const { paras } = await open(rtf)
    expect(paras[0].runs.map((r) => (r.t === 'text' ? [r.text, r.tc?.k] : []))).toEqual([['keep ', undefined], ['added', 'ins'], ['removed', 'del'], [' end', undefined]])
  })
})

const fixture = async (name: string) => new Uint8Array(await Bun.file(`${import.meta.dir}/fixtures/legacy/${name}`).arrayBuffer())

describe('fixtures', () => {
  test('sample.rtf (Word layout): styles, lists, table, picture, header / footer, footnote, links', async () => {
    const { info, paras, tables, meta } = await open(await fixture('sample.rtf'))
    expect(info.converted).toBe('rtf')
    expect(info.kind).toBe('docx')
    expect(paras[0]).toMatchObject({ sid: 'Title' })
    expect(textOf(paras[0])).toBe('Quarterly Report')
    const headings = paras.filter((p) => p.sid === 'Heading1' || p.sid === 'Heading2').map(textOf)
    expect(headings).toEqual(['Highlights', 'Next steps', 'Figures', 'Table'])
    expect(paras.filter((p) => p.marker).map((p) => p.marker!.text)).toEqual(['•', '•', 'o', '•', '1.', '2.', 'a.', '3.'])
    const body = paras[1]
    expect(textOf(body)).toContain('café € and “quotes”. Visit example.com.[1]')
    expect(run(body, 'example.com').href).toBe('https://example.com')
    expect(run(body, 'bold').s.b).toBe(true)
    expect(run(body, '2').s.va).toBeDefined()
    expect(paras.some((p) => p.runs.some((r) => r.t === 'img'))).toBe(true)
    const t = tables[0]
    expect(t.rows.length).toBe(5)
    expect(t.rows[0].header).toBe(true)
    expect(t.rows[0].cells[0].shd).toBe('#d9e2f3')
    expect(t.rows[4].cells[0].colSpan).toBe(3)
    expect(cellText(t, 4, 1)).toBe('750')
    expect(textOf(meta.header![0] as Paragraph)).toBe('Office Engine\tQuarterly Report\t2026')
    expect(textOf(meta.footer![0] as Paragraph)).toBe('Page {PAGE} of {NUMPAGES}')
    expect(meta.styles!.find((s) => s.id === 'Normal')?.preview?.font).toContain('Calibri')
    expect(meta.styles!.map((s) => s.canon).filter(Boolean)).toEqual(expect.arrayContaining(['normal', 'title', 'h1', 'h2']))
    const back = paras.find((p) => textOf(p).startsWith('Note: '))!
    expect(run(back, 'Highlights').href).toBe('#highlights')
    expect(back.ps.shd).toBe('#f2f2f2')
    expect(paras.find((p) => textOf(p) === 'Appendix')?.pb).toBe(true)
  })

  test('textutil.rtf (Cocoa): formatting, lists, table, link', async () => {
    const { paras, tables } = await open(await fixture('textutil.rtf'))
    expect(textOf(paras[0])).toBe('Project Notes')
    expect(runs(paras[0])[0].s).toMatchObject({ b: true, sz: 24 })
    expect(run(paras[1], 'a link').href).toBe('https://example.com/docs')
    expect(run(paras[1], 'red').s.color).toBe('#b00004')
    expect(paras.filter((p) => p.marker).map((p) => [textOf(p), p.marker!.text])).toEqual([
      ['Write the parser', '•'],
      ['Test real files', '•'],
      ['Word and pandoc', '◦'],
      ['First step', '1'],
      ['Second step', '2'],
    ])
    expect(paras.find((p) => textOf(p) === 'Centered line')?.ps.align).toBe('center')
    expect(cellText(tables[0], 1, 0)).toBe('Alpha')
    expect(tables[0].rows[2].cells[0].colSpan).toBe(2)
    expect(textOf(paras.at(-1)!)).toBe('Café costs 5 € — done.')
  })

  test('pandoc.rtf: picture, lists, table, link', async () => {
    const { paras, tables } = await open(await fixture('pandoc.rtf'))
    expect(textOf(paras[0])).toBe('Quarterly Report')
    expect(paras.some((p) => p.runs.some((r) => r.t === 'img' && r.w === 324 && r.h === 162))).toBe(true)
    expect(paras.filter((p) => p.marker).length).toBe(6)
    expect(cellText(tables[0], 0, 0)).toBe('Region')
    expect(tables[0].rows[0].cells[0].blocks.length).toBe(1)
    expect(paras.some((p) => runs(p).some((r) => r.href === 'https://example.com'))).toBe(true)
  })
})

describe('large files', () => {
  test('a few megabytes of text and hex pictures convert quickly', async () => {
    const pic = hex(png(64, 64))
    const parts: string[] = []
    for (let k = 0; k < 6000; k++) {
      parts.push(String.raw`{\pard\sa120 Paragraph ${k} with {\b bold} and {\i italic} text caf\'e9 \u8364\'80.\par}` + '\n')
      if (k % 100 === 0) parts.push(String.raw`{\pard\qc{\pict\pngblip\picwgoal720\pichgoal720 ` + pic + '}\\par}\n')
    }
    const rtf = doc(parts.join(''))
    const t = performance.now()
    const blob = await rtfToDocx(bytes(rtf))
    expect(performance.now() - t).toBeLessThan(10000)
    expect(blob.size).toBeGreaterThan(1000)
    const { paras } = await open(rtf)
    expect(paras.length).toBe(6060)
  }, 30000)
})

describe('comments', () => {
  const PRICE =
    String.raw`The {\*\atrfstart 1}price{\*\atrfend 1}{\*\atnid AB}{\*\atnauthor Alice}\chatn{\*\annotation{\*\atnref 1}{\*\atndate 132326036}\pard\plain Check this number.\par\b Twice.} is final.\par`

  test('are read with their author, initials, date and range', async () => {
    const rtf = doc(PRICE)
    const document = await part(rtf)
    expect(document).toMatch(/The <\/w:t><\/w:r><w:commentRangeStart w:id="0"\/>.*>price<.*<w:commentRangeEnd w:id="0"\/><w:r><w:commentReference w:id="0"\/><\/w:r>.*> is final\./)
    expect(document).not.toContain('Check this number')
    const xml = await part(rtf, 'word/comments.xml')
    expect(xml).toMatch(/<w:comment w:id="0" w:author="Alice" w:date="2026-03-04T10:20:00Z" w:initials="AB">/)
    expect(xml).toContain('Check this number.')
    expect(xml.match(/<w:p>/g)).toHaveLength(2)
    expect(xml).toContain('<w:b/>')
    expect(texts((await open(rtf)).paras)).toEqual(['The price is final.'])
  })

  test('a reply, a comment without a range, and a range without a comment', async () => {
    const rtf = doc(
      PRICE +
        String.raw`\pard {\*\atrfstart 9}open{\*\atnid C}{\*\atnauthor Carl}{\*\annotation{\*\atnref 2}{\*\atnparent 1}\pard\plain Agreed.} end{\*\atrfend 7}\par`,
    )
    const document = await part(rtf)
    expect(document).toContain('<w:commentReference w:id="1"/>')
    expect(document).not.toContain('w:atn=')
    expect(document).not.toContain('<w:commentRangeStart w:id="1"/>')
    const xml = await part(rtf, 'word/comments.xml')
    const ids = [...xml.matchAll(/w14:paraId="(\w+)"/g)].map((m) => m[1])
    expect(await part(rtf, 'word/commentsExtended.xml')).toContain(`w15:paraIdParent="${ids[0]}"`)
    expect(await names(rtf)).toContain('word/commentsExtended.xml')
  })

  test('a comment in a footnote and in a table cell', async () => {
    const note = String.raw`{\*\atnid A}{\*\atnauthor Ann}{\*\annotation\pard\plain Note this.}`
    const rtf = doc(String.raw`Body{\footnote \chftn Foot ${note}text.}\par\trowd\cellx3000\pard\intbl cell ${note}\cell\row\pard\par`)
    expect(await part(rtf, 'word/footnotes.xml')).toContain('<w:commentReference w:id="0"/>')
    expect(await part(rtf)).toContain('<w:commentReference w:id="1"/>')
  })

  test('many comments take time in proportion', async () => {
    const one = (k: number) => String.raw`{\*\atrfstart ${k}}w{\*\atrfend ${k}}{\*\atnid A}{\*\annotation{\*\atnref ${k}}\pard\plain c} `
    const time = async (n: number) => {
      const rtf = doc(Array.from({ length: n }, (_, k) => one(k)).join('') + String.raw`\par`)
      const t = performance.now()
      await part(rtf)
      return performance.now() - t
    }
    await time(500)
    const small = await time(2000)
    expect(await time(16000)).toBeLessThan(small * 30 + 500)
  })
})

describe('numbers Word counts itself (#796)', () => {
  const f = (instr: string, result = '{\\fldrslt}') => `{\\field{\\*\\fldinst ${instr}}${result}}`

  test('AUTONUM and SEQ without a result are written with their number, and stay fields', async () => {
    const rtf = doc(
      `Article ${f('AUTONUM')} Scope\\par Article ${f('AUTONUM', '')} Terms\\par {\\b ${f('AUTONUM', '{\\fldrslt }')}} bold\\par ` +
        `Figure ${f('SEQ Figure')}\\par Figure ${f('SEQ Figure', '{\\fldrslt 7}')}\\par Figure ${f('SEQ Figure')}\\par`,
    )
    const { paras } = await open(rtf)
    expect(texts(paras)).toEqual(['Article [1.] Scope', 'Article [2.] Terms', '[3.] bold', 'Figure [1]', 'Figure 7', 'Figure [8]'])
    const xml = await part(rtf)
    expect(xml).toContain('<w:fldSimple w:instr=" AUTONUM ">')
    expect(xml).toContain('<w:fldSimple w:instr=" SEQ Figure ">')
    expect(xml).toMatch(/<w:rPr><w:b\/>.{0,200}<w:t[^>]*>3\.</)
  })

  test('the level is that of the heading, and a sequence with \\s starts again after one', async () => {
    const h = (level: number, text: string) => `\\pard\\outlinelevel${level} ${text}\\par\\pard `
    const rtf = doc(
      h(0, `${f('AUTONUMLGL')} One`) +
        h(1, `${f('AUTONUMLGL')} Sub`) +
        `${f('AUTONUMLGL')} body\\par Eq ${f('SEQ Eq \\\\s 1')}\\par ` +
        h(0, `${f('AUTONUMLGL')} Two`) +
        `Eq ${f('SEQ Eq \\\\s 1')}\\par`,
    )
    const { paras } = await open(rtf)
    expect(texts(paras)).toEqual(['[1.] One', '[1.1.] Sub', '[1.1.1.] body', 'Eq [1]', '[2.] Two', 'Eq [1]'])
  })
})

describe('tables and sections', () => {
  const row = (def: string) => `\\trowd${def}\\cellx1500\\cellx3000\\pard\\intbl A\\cell B\\cell\\row\\pard After\\par`

  test('a table with text around it keeps its place (#793)', async () => {
    const xml = await part(doc(row('\\tposxr\\tposy0\\tphmrg\\tpvpara\\tdfrmtxtLeft180\\tdfrmtxtRight180')))
    expect(xml).toContain('<w:tblPr><w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:horzAnchor="margin" w:tblpXSpec="right" w:tblpY="0"/><w:tblW ')
    const abs = await part(doc(row('\\tposnegx-200\\tposy500\\tphpg\\tpvpg\\tdfrmtxtTop100\\tdfrmtxtBottom50\\tabsnoovrlp1')))
    expect(abs).toContain('<w:tblpPr w:topFromText="100" w:bottomFromText="50" w:vertAnchor="page" w:horzAnchor="page" w:tblpX="-200" w:tblpY="500"/><w:tblOverlap w:val="never"/><w:tblW ')
    expect(await part(doc(row('')))).not.toContain('tblpPr')
    const { blocks } = await open(doc(row('\\tposxc')))
    expect(blocks[0].t).toBe('tbl')
    // and the view and the PDF have it: the table floats beside the paragraph after it
    const { tables } = await open(doc(row('\\tposxr\\tpvpara\\tphmrg\\tdfrmtxtLeft180')))
    expect(tables[0].fl).toMatchObject({ hRel: 'margin', hAlign: 'right', vRel: 'paragraph', dist: [0, 0, 0, 9] })
  })

  test('a right-to-left table keeps its columns from the right (#794)', async () => {
    const xml = await part(doc(row('\\rtlrow')))
    expect(xml).toContain('<w:tblPr><w:bidiVisual/><w:tblW ')
    // "right" as a side of the page is where such a table starts
    expect(await part(doc(row('\\rtlrow\\trqr')))).not.toContain('<w:jc ')
    expect(await part(doc(row('\\rtlrow\\trqc')))).toContain('<w:jc w:val="center"/>')
    expect(await part(doc(row('\\trqr')))).toContain('<w:jc w:val="right"/>')
    expect(await part(doc(row('\\rtlrow\\ltrrow')))).not.toContain('bidiVisual')
  })

  test('a section written from top to bottom stays so (#795)', async () => {
    const xml = await part(doc('\\sectd\\titlepg\\stextflow1\\rtlsect\\pard text\\par'))
    expect(xml).toMatch(/<w:titlePg\/><w:textDirection w:val="tbRl"\/>(<w:bidi\/>)?<\/w:sectPr>/)
    const two = await part(doc('\\sectd\\stextflow1 one\\par\\sect\\sectd two\\par'))
    expect(two.match(/<w:textDirection /g)).toHaveLength(1)
  })
})

describe('settings of the document and the page', () => {
  const settings = async (words: string) => await part(doc('\\pard text\\par', words), 'word/settings.xml')

  test('changes tracked, protection and hyphenation stay on (#873)', async () => {
    const all = await settings('\\revisions\\formprot\\enforceprot1\\hyphauto1')
    expect(all).toContain('<w:trackRevisions/><w:documentProtection w:edit="forms" w:enforcement="1"/>')
    expect(all).toContain('<w:autoHyphenation/>')
    expect(await settings('\\annotprot')).toContain('<w:documentProtection w:edit="comments" w:enforcement="1"/>')
    expect(await settings('\\revprot\\enforceprot0')).toContain('<w:documentProtection w:edit="trackedChanges" w:enforcement="0"/>')
    expect(await settings('\\enforceprot1\\protlevel3')).toContain('w:edit="readOnly" w:enforcement="1"')
    // what Word writes for an unprotected document
    expect(await settings('\\enforceprot0\\protlevel0\\hyphauto0')).not.toMatch(/documentProtection|autoHyphenation|trackRevisions/)
  })

  test('the spaces of two paragraphs are added up unless the file says otherwise (#665)', async () => {
    expect(await settings('')).toContain('<w:compat><w:doNotUseHTMLParagraphAutoSpacing/><w:compatSetting ')
    expect(await settings('\\htmautsp')).not.toContain('doNotUseHTML')
  })

  test('the page colour (#874)', async () => {
    const bg = (props: string) => `{\\*\\background{\\shp{\\*\\shpinst\\shpleft0\\shptop0{\\sp{\\sn shapeType}{\\sv 1}}${props}{\\sp{\\sn fBackground}{\\sv 1}}}}}\\viewbksp1`
    const rtf = doc('\\pard text\\par', bg('{\\sp{\\sn fillColor}{\\sv 65535}}{\\sp{\\sn fFilled}{\\sv 1}}'))
    expect(await part(rtf)).toContain('<w:background w:color="FFFF00"/><w:body>')
    expect(await part(rtf, 'word/settings.xml')).toContain('<w:displayBackgroundShape/>')
    expect(texts((await open(rtf)).paras)).toEqual(['text'])
    for (const props of ['', '{\\sp{\\sn fillColor}{\\sv 16777215}}', '{\\sp{\\sn fillColor}{\\sv 255}}{\\sp{\\sn fFilled}{\\sv 0}}']) {
      expect(await part(doc('\\pard text\\par', bg(props)))).not.toContain('w:background')
    }
  })
})

describe('comments and floating tables: where the file says too little or too much', () => {
  const atn = (ref: number, text: string) => `{\\*\\atnid AB}{\\*\\atnauthor Ann}\\chatn{\\*\\annotation{\\*\\atnref ${ref}}\\pard ${text}}`
  const range = (ref: number, text: string) => `{\\*\\atrfstart ${ref}}${text}{\\*\\atrfend ${ref}}`
  const marks = (xml: string) => [...xml.matchAll(/<w:comment(RangeStart|RangeEnd|Reference) w:id="(\d+)"\/>/g)].map((m) => `${m[1]} ${m[2]}`)

  test('a comment in a header or a text box is left out, with its range', async () => {
    const box = `{\\shp{\\*\\shpinst\\shpleft0\\shptop0\\shpright2000\\shpbottom1000{\\shptxt\\pard ${range(2, 'boxed')}${atn(2, 'in a box')}\\par}}}`
    const rtf = doc(`{\\header\\pard ${range(1, 'head')}${atn(1, 'in the header')}\\par}\\pard ${box}${range(3, 'body')}${atn(3, 'kept')}\\par`)
    expect(marks(await part(rtf))).toEqual(['RangeStart 0', 'RangeEnd 0', 'Reference 0'])
    expect(await part(rtf, 'word/header1.xml')).not.toContain('w:comment')
    const comments = await part(rtf, 'word/comments.xml')
    expect(comments.match(/<w:comment /g)).toHaveLength(1)
    expect(comments).toContain('kept')
    // none at all: no part
    expect(await names(doc(`{\\header\\pard ${atn(1, 'x')}\\par}\\pard text\\par`))).not.toContain('word/comments.xml')
  })

  test('a range said twice is one range', async () => {
    const xml = await part(doc(`\\pard {\\*\\atrfstart 1}a{\\*\\atrfstart 1}b{\\*\\atrfend 1}c{\\*\\atrfend 1}${atn(1, 'note')}\\par`))
    expect(marks(xml)).toEqual(['RangeStart 0', 'RangeEnd 0', 'Reference 0'])
  })

  test('a comment inside an empty SEQ result stays', async () => {
    const rtf = doc(`\\pard Figure {\\field{\\*\\fldinst SEQ Figure}{\\fldrslt ${range(1, '')}${atn(1, 'on the number')}}}\\par`)
    const xml = await part(rtf)
    expect(marks(xml)).toEqual(['RangeStart 0', 'RangeEnd 0', 'Reference 0'])
    expect(xml).toContain('<w:fldSimple w:instr=" SEQ Figure ">')
  })

  test('distances from the text alone do not make a table float', async () => {
    const xml = await part(doc('\\trowd\\tdfrmtxtLeft180\\tdfrmtxtRight180\\tabsnoovrlp1\\cellx1500\\pard\\intbl A\\cell\\row\\pard\\par'))
    expect(xml).not.toContain('tblpPr')
    expect(xml).not.toContain('tblOverlap')
  })
})

describe('comments that lose a reply between them, and a bookmark in an empty number', () => {
  test('a reply to a dropped reply answers the comment that began the thread', async () => {
    const atn = (ref: number, text: string, parent?: number) => `{\\*\\atnid AB}{\\*\\atnauthor Ann}\\chatn{\\*\\annotation{\\*\\atnref ${ref}}${parent ? `{\\*\\atnparent ${parent}}` : ''}\\pard ${text}}`
    const rtf = doc(`\\pard a${atn(1, 'first')}\\par {\\header\\pard ${atn(2, 'in the header', 1)}\\par}\\pard b${atn(3, 'third', 2)}\\par`)
    const comments = await part(rtf, 'word/comments.xml')
    expect(comments.match(/<w:comment /g)).toHaveLength(2)
    const extended = await part(rtf, 'word/commentsExtended.xml')
    expect(extended).toContain('w15:paraIdParent="10000001"')
  })

  test('the field stands where its empty result began, a bookmark’s end after it', async () => {
    const rtf = doc('\\pard {\\*\\bkmkstart _Ref1}Figure {\\field{\\*\\fldinst SEQ Figure}{\\fldrslt {\\*\\bkmkend _Ref1}}}\\par')
    expect(await part(rtf)).toMatch(/<w:bookmarkStart[^>]*>.*<w:fldSimple w:instr=" SEQ Figure ">.*<\/w:fldSimple><w:bookmarkEnd/)
  })
})

describe('a page background with a fill of another kind', () => {
  const sp = (n: string, v: string | number) => `{\\sp{\\sn ${n}}{\\sv ${v}}}`
  const bg = (props: string) => doc('\\pard text\\par', `{\\*\\background{\\shp{\\*\\shpinst\\shpleft0\\shptop0${sp('shapeType', 1)}${props}${sp('fBackground', 1)}}}}`)

  test('gradient and texture give the fill colour, and no shape or picture is drawn', async () => {
    const png = '89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489'
    for (const props of [sp('fillType', 7) + sp('fillColor', 255) + sp('fillBackColor', 0), sp('fillType', 2) + sp('fillColor', 255) + sp('fillBlip', `{\\pict\\pngblip ${png}}`)]) {
      const xml = await part(bg(props))
      expect(xml).toContain('<w:background w:color="FF0000"/>')
      expect(xml).not.toContain('<w:drawing>')
      expect(texts((await open(bg(props))).paras)).toEqual(['text'])
    }
    expect(await part(bg(sp('fillType', 9) + sp('fillColor', 255)))).not.toContain('w:background')
  })

  test('what stands in for the shape in a reader without shapes is not text of the page', async () => {
    const rtf = bg(sp('fillColor', 255)).replace(/\}\}(?=\s*\\pard text)/, '{\\shprslt\\pard behind\\par}}}')
    expect(rtf).toContain('behind')
    expect(await part(rtf)).toContain('<w:background w:color="FF0000"/>')
    expect(texts((await open(rtf)).paras)).toEqual(['text'])
  })
})

test('drop caps (\\dropcapli, \\dropcapt)', async () => {
  const xml = await part(doc(String.raw`\pard\keepn\dropcapli3\dropcapt1 D\par\pard\dropcapli2\dropcapt2 M\par\pard rop\par`))
  expect(xml).toContain('w:dropCap="drop" w:lines="3"')
  expect(xml).toContain('w:dropCap="margin" w:lines="2"')
})
