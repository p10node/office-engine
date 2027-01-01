import { describe, expect, test } from 'bun:test'
import type { Block, Paragraph, Table } from '../src/core/docx/types'
import { isMsg, mailTextFormat, openMail, readEml, readEmlx, readMsg } from '../src/core/mail'
import { lcidCodepage } from '../src/core/mail/msg'
import { binary, decodeCharset, decodeWords, metaCharset, parseAddresses, parseDate, parseParams, quotedPrintable, signedContent, unenrich, unflow } from '../src/core/mail/mime'
import { pictureSize } from '../src/core/mail/picture'
import { decompressRtf, unwrapRtf } from '../src/core/mail/rtf'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeCfb } from './cfb-writer'
import { b64, compressRtf, concat, latin1, msgFile, png, sampleEml, sampleMsg, utf8 } from './mail-builder'

async function open(bytes: Uint8Array, name: string, params: Record<string, unknown> = {}) {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info = await engine.open(new Blob([bytes as Uint8Array<ArrayBuffer>]), { name, ...params })
  await engine.call('docx.start', [])
  const done = events.find((e) => e.event === 'docx:done')?.data
  if (done?.error) throw new Error(done.error)
  const blocks: Block[] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
  return { engine, info, blocks }
}

const textOf = (b: Block): string =>
  b.t === 'p' ? b.runs.map((r) => (r.t === 'text' ? r.text : r.t === 'img' ? '<img>' : '')).join('') : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('/')).join(' | ')).join('\n') : ''
const allText = (blocks: Block[]) => blocks.map(textOf).join('\n')
const tables = (blocks: Block[]) => blocks.filter((b): b is Table => b.t === 'tbl')
const paras = (blocks: Block[]) => blocks.filter((b): b is Paragraph => b.t === 'p')

/** an Internet message of header lines and a body */
const eml = (headers: string[], body: string) => latin1([...headers, '', body].join('\r\n'))

/** a DER element: its tag, its length, its content */
const der = (tag: number, ...content: Uint8Array[]) => {
  const body = concat(content)
  const len = body.length < 0x80 ? [body.length] : body.length < 0x100 ? [0x81, body.length] : [0x82, body.length >> 8, body.length & 0xff]
  return concat([Uint8Array.of(tag, ...len), body])
}
/** a BER element of no stated length: its content, then the end-of-contents mark */
const ber = (tag: number, ...content: Uint8Array[]) => concat([Uint8Array.of(tag, 0x80), ...content, Uint8Array.of(0, 0)])
const OID_DATA = Uint8Array.of(0x06, 0x09, 0x2a, 0x86, 0x48, 0x86, 0xf7, 0x0d, 0x01, 0x07, 0x01)
const OID_SIGNED = Uint8Array.of(0x06, 0x09, 0x2a, 0x86, 0x48, 0x86, 0xf7, 0x0d, 0x01, 0x07, 0x02)
const OID_ENVELOPED = Uint8Array.of(0x06, 0x09, 0x2a, 0x86, 0x48, 0x86, 0xf7, 0x0d, 0x01, 0x07, 0x03)
const VERSION = Uint8Array.of(0x02, 0x01, 0x01)
/** a CMS SignedData around `content` (no signers: the signature is not what is read) */
const signedData = (content: Uint8Array) => der(0x30, OID_SIGNED, der(0xa0, der(0x30, VERSION, der(0x31), der(0x30, OID_DATA, der(0xa0, der(0x04, content))), der(0x31))))
/** the same as mail programs stream it: lengths left out, the content in pieces */
const signedDataStreamed = (...pieces: Uint8Array[]) =>
  ber(0x30, OID_SIGNED, ber(0xa0, ber(0x30, VERSION, der(0x31), ber(0x30, OID_DATA, ber(0xa0, ber(0x24, ...pieces.map((p) => der(0x04, p))))), der(0x31))))

describe('mail: Internet message headers', () => {
  test('encoded words: B and Q, charsets, a character split between two words, spaces between words dropped', () => {
    expect(decodeWords('=?UTF-8?B?w6l0w6k=?= report')).toBe('été report')
    expect(decodeWords('=?iso-8859-1?Q?Caf=E9_cr=E8me?=')).toBe('Café crème')
    // "€" (E2 82 AC) split over two words
    expect(decodeWords('=?utf-8?Q?Price_=E2=82?= =?utf-8?Q?=AC5?=')).toBe('Price €5')
    expect(decodeWords('=?utf-8?q?a?= b =?utf-8?q?c?=')).toBe('a b c')
    // 8-bit UTF-8 in a header (RFC 6532)
    expect(decodeWords(String.fromCharCode(...utf8('Grüße')))).toBe('Grüße')
    // an unknown charset: read as UTF-8
    expect(decodeWords('=?x-unknown?Q?plain?=')).toBe('plain')
  })

  test('addresses: names quoted, with commas, encoded, in comments; groups; mailto', () => {
    expect(parseAddresses('"Lee, Mei" <mei@x.org>, Bob <bob@y.com>, ann@z.org (Ann Z), plain@w.net')).toEqual([
      { name: 'Lee, Mei', addr: 'mei@x.org' },
      { name: 'Bob', addr: 'bob@y.com' },
      { name: 'Ann Z', addr: 'ann@z.org' },
      { name: '', addr: 'plain@w.net' },
    ])
    expect(parseAddresses('=?utf-8?Q?Doe=2C_J=C3=BCrgen?= <j@x.de>')).toEqual([{ name: 'Doe, Jürgen', addr: 'j@x.de' }])
    expect(parseAddresses('Team: a@x.org, b@x.org;, undisclosed-recipients:;')).toEqual([
      { name: '', addr: 'a@x.org' },
      { name: '', addr: 'b@x.org' },
    ])
    expect(parseAddresses('<mailto:m@x.org>')).toEqual([{ name: '', addr: 'm@x.org' }])
  })

  test('parameters: quoted, RFC 2231 encoded and continued, encoded words in a quoted name', () => {
    expect(parseParams('text/HTML; charset="utf-8"; format=flowed')).toEqual({ value: 'text/html', params: { charset: 'utf-8', format: 'flowed' } } as any)
    expect(parseParams("attachment; filename*=UTF-8''r%C3%A9sum%C3%A9.pdf").params.filename).toBe('résumé.pdf')
    expect(parseParams("attachment; filename*0*=UTF-8''long%20na; filename*1=me.txt").params.filename).toBe('long name.txt')
    expect(parseParams('attachment; filename="=?UTF-8?B?w7xiZXIucGRm?="').params.filename).toBe('über.pdf')
  })

  test('text and headers a hostile or Unicode file has: text/enriched read in a time that grows with its length; Unicode names kept', () => {
    const t0 = performance.now()
    expect(unenrich('<param>'.repeat(200_000) + 'x')).toBe('x')
    expect(performance.now() - t0).toBeLessThan(2000)
    expect(unenrich('a<param>p</param>b<PARAM>no end')).toBe('abno end')
    // (an Outlook item's headers are text already, not bytes)
    expect(parseAddresses('田中 太郎 <t@x.jp>, Ελένη <e@x.gr>')).toEqual([
      { name: '田中 太郎', addr: 't@x.jp' },
      { name: 'Ελένη', addr: 'e@x.gr' },
    ])
  })

  test('format=flowed: soft breaks joined, quotes kept apart, space-stuffing undone', () => {
    expect(unflow('A line that \r\ngoes on.\r\n> quoted \r\n> more\r\n plain', false)).toBe('A line that goes on.\n> quoted more\nplain')
    expect(unflow('one \r\ntwo', true)).toBe('onetwo')
  })

  test('format=flowed: the line that starts the signature is one of its own, also after a line that flows', () => {
    expect(unflow('reply flows \r\n-- \r\nsig', false)).toBe('reply flows \n-- \nsig')
    expect(unflow('> quoted \r\n> -- \r\n> sig', false)).toBe('> quoted \n> -- \n> sig')
    // (two dashes with no blank after them are text)
    expect(unflow('one \r\n--', false)).toBe('one --')
  })

  test('quoted-printable: a soft line break with blanks after it; blanks inside a line and in encoded words are kept', () => {
    expect(quotedPrintable('This is a long li= \r\nne.')).toBe('This is a long line.')
    expect(quotedPrintable('a=\t \nb =\r\nc = d=20\r\ne')).toBe('ab c = d \r\ne')
    expect(decodeWords('=?utf-8?Q?one_?= =?utf-8?Q?two?=')).toBe('one two')
  })

  test('utf-16: the byte order mark says which way round, in a part and in a header', () => {
    expect(decodeCharset(new Uint8Array([0xfe, 0xff, 0, 0x48, 0, 0x69]), 'utf-16')).toBe('Hi')
    expect(decodeCharset(new Uint8Array([0xff, 0xfe, 0x48, 0, 0x69, 0]), 'utf-16')).toBe('Hi')
    expect(decodeCharset(new Uint8Array([0x48, 0, 0x69, 0]), 'utf-16le')).toBe('Hi')
    expect(decodeWords('=?utf-16?B?/v8ASABp?=')).toBe('Hi')
  })

  test('dates: a day its month does not have is no date', () => {
    const iso = (s: string) => parseDate(s)?.toISOString()
    expect(iso('Tue, 31 Feb 2026 09:15:00 +0100')).toBeUndefined()
    expect(iso('31-Apr-2026 09:15:00 +0100')).toBeUndefined()
    expect(iso('29 Feb 26 09:15:00 +0100')).toBeUndefined()
    expect(iso('2026-02-31T10:00:00Z')).toBeUndefined()
    expect(iso('2026-02-28T10:00:00Z')).toBe('2026-02-28T10:00:00.000Z')
    expect(iso('Tue Feb 31 10:00:00 2026')).toBeUndefined()
    expect(iso('Sun Feb 29 10:00:00 +0100 2026')).toBeUndefined()
    expect(iso('Thu Feb 29 10:00:00 +0000 2024')).toBe('2024-02-29T10:00:00.000Z')
    expect(iso('Thu, 29 Feb 2024 00:15:00 +0100')).toBe('2024-02-28T23:15:00.000Z')
    expect(iso('Sat, 31 Jan 26 23:15:00 -0500 (EST)')).toBe('2026-02-01T04:15:00.000Z')
  })

  test('the charset an HTML document names: both forms of <meta>, a byte order mark first, UTF-16 is not believed', () => {
    expect(metaCharset(latin1('<html><head><meta charset="windows-1251">'))).toBe('windows-1251')
    expect(metaCharset(latin1("<META http-equiv='Content-Type' content='text/html; charset=koi8-r'>"))).toBe('koi8-r')
    expect(metaCharset(concat([Uint8Array.of(0xef, 0xbb, 0xbf), latin1('<meta charset=iso-8859-1>')]))).toBe('utf-8')
    for (const label of ['utf-16', 'UTF-16BE', 'unicode', 'ucs-2', 'iso-10646-ucs-2', 'csunicode', 'unicodefeff', 'unicodefffe']) expect(metaCharset(latin1(`<meta charset=${label}>`))).toBe('utf-8')
    // (one in a comment names nothing, also in one that is not closed; `<!-->` is a whole comment)
    expect(metaCharset(latin1('<!-- <meta charset=koi8-r> --><meta charset=utf-8>'))).toBe('utf-8')
    expect(metaCharset(latin1('<!--[if !mso]><!--><meta charset=koi8-r><!--<![endif]-->'))).toBe('koi8-r')
    expect(metaCharset(latin1('<!--><meta charset=koi8-r><!-- x -->'))).toBe('koi8-r')
    expect(metaCharset(latin1('<!-- <meta charset=koi8-r>'))).toBeUndefined()
    expect(metaCharset(latin1('<p>charset=koi8-r</p>'))).toBeUndefined()
  })
})

describe('mail: Internet message structure', () => {
  test('the sample: subject, people, date, the HTML of the alternatives, the related picture shown, the CSV attached', () => {
    const m = readEml(sampleEml())
    expect(m.subject).toBe('Quarterly review – agenda')
    expect(m.from).toEqual([{ name: 'Ana Martínez', addr: 'ana@example.org' }])
    expect(m.to.map((a) => a.name)).toEqual(['Jonas Weber', 'Lee, Mei'])
    expect(m.cc).toEqual([{ name: '', addr: 'team@example.com' }])
    expect(m.date?.toISOString()).toBe('2026-11-19T08:14:00.000Z')
    expect(m.body.length).toBe(1)
    expect('html' in m.body[0] && m.body[0].html).toContain('<h2>Quarterly review: agenda</h2>')
    expect(m.attachments.map((a) => [a.name, a.type, a.cid])).toEqual([
      ['logo.png', 'image/png', 'logo@example.org'],
      ['q3-figures.csv', 'text/csv', undefined],
    ])
  })

  test('a plain message: no MIME headers, LF line ends, quoted-printable in another charset', () => {
    const m = readEml(latin1('From: a@x.org\nTo: b@y.org\nSubject: Hi\nContent-Type: text/plain; charset=iso-8859-1\nContent-Transfer-Encoding: quoted-printable\n\nCaf=E9 =\nat noon'))
    expect(m.body).toEqual([{ text: 'Café at noon' }])
  })

  test('mixed parts: text after an attachment goes on in the body; signatures dropped; a forwarded message read', () => {
    const inner = ['From: Old <old@x.org>', 'Subject: Original', 'Date: Mon, 2 Nov 2026 10:00:00 +0000', '', 'The first message.'].join('\r\n')
    const m = readEml(
      eml(
        ['From: a@x.org', 'Subject: Fwd', 'Content-Type: multipart/signed; boundary=s; protocol="application/pkcs7-signature"'],
        [
          '--s',
          'Content-Type: multipart/mixed; boundary=m',
          '',
          '--m',
          'Content-Type: text/plain',
          '',
          'Before.',
          '--m',
          'Content-Type: application/octet-stream; name=data.bin',
          'Content-Transfer-Encoding: base64',
          '',
          b64(Uint8Array.of(1, 2, 3)),
          '--m',
          'Content-Type: text/plain',
          'Content-Disposition: inline',
          '',
          'After.',
          '--m',
          'Content-Type: message/rfc822',
          '',
          inner,
          '--m--',
          '--s',
          'Content-Type: application/pkcs7-signature; name=smime.p7s',
          '',
          'MIAG',
          '--s--',
        ].join('\r\n'),
      ),
    )
    expect(m.body).toEqual([{ text: 'Before.' }, { text: 'After.' }])
    expect(m.attachments.map((a) => a.name)).toEqual(['data.bin', 'Original.eml'])
    expect([...m.attachments[0].data!]).toEqual([1, 2, 3])
    expect(m.attachments[1].message).toMatchObject({ subject: 'Original', from: [{ name: 'Old', addr: 'old@x.org' }], body: [{ text: 'The first message.' }] })
  })

  test('a message cut short still shows what is there; an encrypted one says so; no date is no date', () => {
    const cut = readEml(eml(['Subject: Cut', 'Content-Type: multipart/alternative; boundary=b'], '--b\r\nContent-Type: text/plain\r\n\r\nPartial te'))
    expect(cut.body).toEqual([{ text: 'Partial te' }])
    const enc = readEml(eml(['Subject: Secret', 'Content-Type: application/pkcs7-mime; smime-type=enveloped-data; name=smime.p7m', 'Content-Transfer-Encoding: base64'], 'MIAGCSqG'))
    expect(enc.encrypted).toBe(true)
    const odd = readEml(eml(['Subject: x', 'Date: sometime soon'], 'x'))
    expect(odd.date).toBeUndefined()
    expect(odd.dateText).toBe('sometime soon')
    const impossible = readEml(eml(['Subject: x', 'Date: Tue, 31 Feb 2026 09:15:00 +0100'], 'x'))
    expect(impossible.date).toBeUndefined()
    expect(impossible.dateText).toBe('Tue, 31 Feb 2026 09:15:00 +0100')
  })

  test('an HTML part with no charset is read in the one its <meta> names; one on the part goes before it', () => {
    // "Привет" in windows-1251
    const hello = '<meta charset="windows-1251"><p>\xcf\xf0\xe8\xe2\xe5\xf2</p>'
    const html = (type: string, body: string) => {
      const [b] = readEml(eml(['Subject: x', `Content-Type: ${type}`], body)).body
      return 'html' in b ? b.html : undefined
    }
    expect(html('text/html', hello)).toContain('<p>Привет</p>')
    expect(html('text/html; charset=iso-8859-1', hello)).toContain('<p>Ïðèâåò</p>')
    // a label nobody knows: UTF-8, else Windows-1252, as with none
    expect(html('text/html', '<meta charset="x-none"><p>caf\xe9</p>')).toContain('<p>café</p>')
    expect(html('text/html', '<p>caf\xc3\xa9</p>')).toBe('<p>café</p>')
    // a label for UTF-16 on a part that can be read as it is
    expect(html('text/html', '<meta charset=unicode><p>Hello there</p>')).toContain('<p>Hello there</p>')
  })

  test('no-break spaces of an HTML message are kept, other white space collapses', async () => {
    const body = '<div>Name:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Ann</div>\r\n<div>&nbsp;&nbsp;&nbsp;&nbsp;indented</div>\r\n<div>one  \t\r\n two &nbsp; three</div>\r\n<div>&#x3000;&#x3000;wide</div>'
    const { blocks } = await open(eml(['From: a@x.org', 'To: b@y.org', 'Subject: Spaces', 'Content-Type: text/html; charset=utf-8'], body), 'a.eml')
    const lines = paras(blocks).map(textOf)
    expect(lines).toContain(`Name:${'\u00a0'.repeat(6)}Ann`)
    expect(lines).toContain(`${'\u00a0'.repeat(4)}indented`)
    expect(lines).toContain('one two \u00a0 three')
    // (the indent of Chinese or Japanese text)
    expect(lines).toContain('\u3000\u3000wide')
  })

  test('a boundary that starts another one: a delimiter is a line of its own, blanks after it are padding', () => {
    const m = readEml(
      eml(
        ['Subject: Nested', 'Content-Type: multipart/mixed; boundary=b1'],
        [
          '--b1 \t',
          'Content-Type: multipart/alternative; boundary=b11',
          '',
          '--b11',
          'Content-Type: text/plain',
          '',
          'Plain.',
          '--b1 is not a delimiter in the middle of a line, nor is the next line one',
          '--b1x',
          '--b11',
          'Content-Type: text/html',
          '',
          '<p>Rich.</p>',
          '--b11--',
          '--b1',
          'Content-Type: text/plain; name=note.txt',
          'Content-Disposition: attachment',
          '',
          'Attached.',
          '--b1--',
          'An epilogue: not shown.',
        ].join('\r\n'),
      ),
    )
    expect(m.body).toEqual([{ html: '<p>Rich.</p>' }])
    expect(m.attachments.map((a) => [a.name, binary(a.data!)])).toEqual([['note.txt', 'Attached.']])
    // the plain alternative keeps the lines that only look like delimiters
    const plain = readEml(eml(['Content-Type: multipart/mixed; boundary=b1'], ['--b1', 'Content-Type: text/plain', '', 'One', '--b1x', '--b11', 'Two', '--b1--'].join('\r\n')))
    expect(plain.body).toEqual([{ text: 'One\r\n--b1x\r\n--b11\r\nTwo' }])
  })

  test('S/MIME signed only: the message inside is read and is not encrypted; one that cannot be read is an attachment', () => {
    const inner = latin1('Content-Type: text/plain\r\n\r\nSigned, not secret.')
    const p7m = ['Content-Type: application/pkcs7-mime; smime-type=signed-data; name=smime.p7m', 'Content-Transfer-Encoding: base64']
    const signed = readEml(eml(['Subject: Signed', ...p7m], b64(signedData(inner))))
    expect(signed.encrypted).toBeUndefined()
    expect(signed.body).toEqual([{ text: 'Signed, not secret.' }])
    expect(signed.attachments).toEqual([])
    // streamed (no lengths, the content in pieces), and not said to be signed: its bytes say so
    const streamed = readEml(eml(['Subject: Signed', 'Content-Type: application/x-pkcs7-mime; name=smime.p7m', 'Content-Transfer-Encoding: base64'], b64(signedDataStreamed(inner.subarray(0, 30), inner.subarray(30)))))
    expect(streamed.encrypted).toBeUndefined()
    expect(streamed.body).toEqual([{ text: 'Signed, not secret.' }])
    expect(signedContent(signedData(inner))).toEqual(inner)
    // damaged: not encrypted, and what is there can be saved
    const damaged = readEml(eml(['Subject: Signed', ...p7m], b64(signedData(inner).subarray(0, 40))))
    expect(damaged.encrypted).toBeUndefined()
    expect(damaged.body).toEqual([])
    expect(damaged.attachments.map((a) => a.name)).toEqual(['smime.p7m'])
    // encrypted content is not read as signed, whatever it is called
    const enveloped = der(0x30, OID_ENVELOPED, der(0xa0, der(0x30, VERSION, der(0x31), der(0x30, OID_DATA, der(0xa0, der(0x04, inner))))))
    expect(signedContent(enveloped)).toBeNull()
    expect(readEml(eml(['Subject: Secret', 'Content-Type: application/pkcs7-mime; name=smime.p7m', 'Content-Transfer-Encoding: base64'], b64(enveloped))).encrypted).toBe(true)
    // bytes that end early, or nest without end, are not read
    expect(signedContent(Uint8Array.of(0x30, 0x80, 0x30, 0x80, 0x30))).toBeNull()
    expect(signedContent(new Uint8Array(200).fill(0x30).map((b, k) => (k % 2 ? 0x80 : b)))).toBeNull()
  })

  test('text/enriched: its commands are left out, "<<" is a "<", a lone line break a space', () => {
    expect(unenrich('<bold>Now</bold> is the time for <italic>all</italic>\r\ngood <<men>\r\n\r\n<color><param>red</param>to come</color>')).toBe('Now is the time for all good <men>\nto come')
    const m = readEml(eml(['Subject: Old', 'Content-Type: text/enriched'], '<bold>Hi</bold> there'))
    expect(m.body).toEqual([{ text: 'Hi there' }])
  })

  test('odd messages as mail programs read them: a type with no subtype, no blank line after the headers, a related root that is not first', () => {
    // "text" alone is plain text (RFC 2045); a file of no known type is an attachment
    expect(readEml(eml(['Subject: x', 'Content-Type: text; charset=us-ascii'], 'Hi')).body).toEqual([{ text: 'Hi' }])
    const odd = readEml(eml(['Subject: x', 'Content-Type: application-x-gzip; name="a.gz"'], 'zz'))
    expect([odd.body, odd.attachments.map((a) => [a.name, a.type])]).toEqual([[], [['a.gz', 'application/octet-stream']]])
    // no blank line: the body is where the lines that are no header start, also in a part
    expect(readEml(latin1('From: a@x.org\r\nSubject: s\r\nno blank line here\r\nnor here')).body).toEqual([{ text: 'no blank line here\r\nnor here' }])
    const parts = readEml(eml(['Content-Type: multipart/mixed; boundary=f'], ['--f', 'Content-Type: text/plain', 'bar', '--f--'].join('\r\n')))
    expect(parts.body).toEqual([{ text: 'bar' }])
    // a header folded without its blank, and Exchange's first line, are not the body
    const folded = readEml(latin1('Microsoft Mail Internet Headers Version 2.0\r\nFrom: a@x.org\r\nX-Long: one\r\ntwo\r\nSubject: kept\r\n\r\nBody'))
    expect([folded.subject, folded.from[0].addr, folded.body]).toEqual(['kept', 'a@x.org', [{ text: 'Body' }]])
    // the root of a related message: the part of the type it says, not a picture before it
    const related = readEml(
      eml(
        ['Content-Type: multipart/related; type="text/html"; boundary=r'],
        ['--r', 'Content-Type: image/png', 'Content-Location: image1', 'Content-Transfer-Encoding: base64', '', b64(png(2, 2)), '--r', 'Content-Type: text/html', '', '<p>def<img src="image1"></p>', '--r--'].join('\r\n'),
      ),
    )
    expect(related.body).toEqual([{ html: '<p>def<img src="image1"></p>' }])
    expect(related.attachments.map((a) => a.location)).toEqual(['image1'])
    // a name with a line break in it
    const named = readEml(eml(['Content-Type: application/pdf', 'Content-Disposition: attachment; filename="=?UTF-8?B?' + Buffer.from('Konto\nauszug.pdf').toString('base64') + '?="'], 'x'))
    expect(named.attachments[0].name).toBe('Konto auszug.pdf')
    // a name with direction marks: shown and saved without them
    const marked = readEml(eml(['Content-Type: application/pdf', "Content-Disposition: attachment; filename*=UTF-8''invoice%E2%80%AEfdp.exe"], 'x'))
    expect(marked.attachments[0].name).toBe('invoicefdp.exe')
  })

  describe('a file beside the text in one multipart/alternative', () => {
    /** a part: its headers, then its text */
    const part = (type: string, text: string, ...headers: string[]) => [`Content-Type: ${type}`, ...headers, '', text].join('\r\n')
    const multi = (kind: string, boundary: string, ...parts: string[]) => part(`multipart/${kind}; boundary=${boundary}`, [...parts.flatMap((p) => [`--${boundary}`, p]), `--${boundary}--`].join('\r\n'))
    const plain = part('text/plain; charset=utf-8', 'Your invoice is attached.')
    const html = part('text/html; charset=utf-8', '<p>Your invoice is attached.</p>')
    const pdf = part('application/pdf; name="invoice.pdf"', '%PDF-1.4', 'Content-Disposition: attachment; filename="invoice.pdf"')
    const mail = (...parts: string[]) => latin1(`Subject: Invoice\r\n${multi('alternative', 'a', ...parts)}`)
    /** what is shown, and the files listed with what they hold */
    const read = (bytes: Uint8Array, by = readEml) => {
      const m = by(bytes)
      return { body: m.body.map((b) => ('html' in b ? b.html : 'text' in b ? b.text : '')), files: m.attachments.map((a) => `${a.name}: ${binary(a.data!)}`) }
    }
    const HTML = ['<p>Your invoice is attached.</p>']
    const PLAIN = ['Your invoice is attached.']
    const PDF = 'invoice.pdf: %PDF-1.4'

    test('is listed and saved as it was sent, wherever it stands', async () => {
      expect(read(mail(plain, html, pdf))).toEqual({ body: HTML, files: [PDF] })
      expect(read(mail(plain, pdf, html))).toEqual({ body: HTML, files: [PDF] })
      expect(read(mail(plain, pdf))).toEqual({ body: PLAIN, files: [PDF] })
      // told by its type too, with no word on it; shown in the line or not
      expect(read(mail(plain, html, part('application/pdf', '%PDF-1.4')))).toEqual({ body: HTML, files: ['attachment-1.pdf: %PDF-1.4'] })
      expect(read(mail(plain, html, part('application/pdf', '%PDF-1.4', 'Content-Disposition: inline; filename="invoice.pdf"')))).toEqual({ body: HTML, files: [PDF] })
      const { engine, info, blocks } = await open(mail(plain, html, pdf), 'a.eml')
      expect((info as any).mail.attachments).toEqual([{ name: 'invoice.pdf', type: 'application/pdf', size: 8 }])
      expect(await ((await engine.call('mail.attachment', [0])) as Blob).text()).toBe('%PDF-1.4')
      expect(allText(blocks)).toContain('Attachments | invoice.pdf  8 B')
    })

    test('a picture the HTML shows from there is drawn, and not listed', async () => {
      const logo = part('image/png; name="logo.png"', b64(png(4, 4)), 'Content-ID: <logo>', 'Content-Transfer-Encoding: base64')
      const { info, blocks } = await open(mail(plain, part('text/html', '<p>Hello <img src="cid:logo" alt="our logo"> Ann</p>'), logo), 'a.eml')
      expect(allText(blocks)).toContain('Hello <img> Ann')
      expect((info as any).mail.attachments).toEqual([])
      // one that is not shown is a file as any other
      expect(readEml(mail(plain, logo)).attachments.map((a) => a.name)).toEqual(['logo.png'])
    })

    test('a text that is attached is a file, and never the text of the message', () => {
      const report = part('text/html; name="report.html"', '<p>42</p>', 'Content-Disposition: attachment; filename="report.html"')
      const log = part('text/plain', 'one', 'Content-Disposition: attachment; filename="log.txt"')
      expect(read(mail(plain, html, report, log))).toEqual({ body: HTML, files: ['report.html: <p>42</p>', 'log.txt: one'] })
      expect(read(mail(plain, report))).toEqual({ body: PLAIN, files: ['report.html: <p>42</p>'] })
      expect(read(mail(plain, part('text/csv; name="q3.csv"', 'a,b'), part('text/csv', 'c,d', 'Content-Disposition: inline; filename="q4.csv"')))).toEqual({ body: PLAIN, files: ['q3.csv: a,b', 'q4.csv: c,d'] })
    })

    test('the forms of the text that are not shown are no files, whatever their headers say of them', () => {
      // (Exchange gives every part a Content-ID, other programs a name to the text in the line)
      const own = ['Content-ID: <1@x.org>', 'Content-Description: text', 'Content-Disposition: inline; filename="Part.001"']
      const named = part('text/plain; name="Part.001"', 'Your invoice is attached.', ...own)
      expect(read(mail(named, part('text/html; name="Part.002"', HTML[0], ...own)))).toEqual({ body: HTML, files: [] })
      expect(read(mail(plain, part('text/x-amp-html', '<html amp4email></html>'), part('text/html', '<p>First</p>'), html))).toEqual({ body: HTML, files: [] })
      expect(read(mail(plain, multi('related', 'r', html)))).toEqual({ body: HTML, files: [] })
      expect(read(mail(multi('alternative', 'i', plain, html), pdf))).toEqual({ body: HTML, files: [PDF] })
    })

    test('the files of a form that is not shown are kept, its text is not; a form of files alone leaves the text to the next', () => {
      expect(read(mail(multi('mixed', 'm', plain, pdf, plain), html))).toEqual({ body: HTML, files: [PDF] })
      expect(read(mail(plain, html, multi('mixed', 'm', pdf)))).toEqual({ body: HTML, files: [PDF] })
      expect(read(mail(plain, multi('mixed', 'm', pdf)))).toEqual({ body: PLAIN, files: [PDF] })
      expect(read(mail(plain, multi('mixed', 'm', html, pdf)))).toEqual({ body: HTML, files: [PDF] })
      // (each form with its own copy of the file: once)
      expect(read(mail(multi('mixed', 'm', plain, pdf), multi('mixed', 'n', html, pdf)))).toEqual({ body: HTML, files: [PDF] })
      expect(read(latin1(multi('mixed', 'm', multi('alternative', 'a', plain, html, pdf), pdf, pdf.replace('1.4', '1.7'))))).toEqual({ body: HTML, files: [PDF, 'invoice.pdf: %PDF-1.7'] })
    })

    test('in a signed message, in one from Apple Mail and in an Outlook item that carries the message it was signed as', () => {
      const all = multi('alternative', 'a', plain, html, pdf)
      const signature = part('application/pkcs7-signature; name=smime.p7s', 'MIAG')
      const whole = { body: HTML, files: [PDF] }
      expect(read(latin1(multi('signed', 's', all, signature)))).toEqual(whole)
      const eml = `Subject: x\n${all}`
      expect(read(latin1(`${eml.length}\n${eml}<plist/>`), readEmlx)).toEqual(whole)
      const p7m = { name: 'smime.p7m', mime: 'application/pkcs7-mime', data: signedData(latin1(all)) }
      expect(read(msgFile({ subject: 'x', messageClass: 'IPM.Note.SMIME', attachments: [p7m] }), readMsg)).toEqual(whole)
      // (a signature is no file)
      expect(read(mail(plain, html, signature))).toEqual({ body: HTML, files: [] })
      // (the message in the one part there is)
      const smime = part('application/pkcs7-mime; name=smime.p7m', b64(signedData(latin1(all))), 'Content-Transfer-Encoding: base64', 'Content-Disposition: attachment; filename=smime.p7m')
      expect(read(mail(smime))).toEqual(whole)
      expect(read(mail(plain, smime)).body).toEqual(PLAIN)
    })
  })

  describe('a text with a name, and no word on whether it is attached', () => {
    const multi = (kind: string, ...parts: string[][]) => [`Content-Type: multipart/${kind}; boundary=${kind}`, '', ...parts.flatMap((p) => [`--${kind}`, ...p]), `--${kind}--`]
    const text = (type: string, body: string, ...headers: string[]) => [`Content-Type: text/${type}`, ...headers, '', body]
    const html = text('html; charset=utf-8; name="mail.html"', '<p>Hello</p>')
    const plain = text('plain; charset=utf-8; name="mail.txt"', 'Hello')
    const pdf = ['Content-Type: application/pdf; name="invoice.pdf"', '', '%PDF-1.4']
    const read = (lines: string[], by = readEml) => {
      const m = by(latin1(['Subject: x', ...lines].join('\r\n')))
      return { body: m.body, files: m.attachments.map((a) => a.name) }
    }

    test('is the message where it is its only part, as in Outlook', async () => {
      expect(read(html)).toEqual({ body: [{ html: '<p>Hello</p>' }], files: ['mail.html'] })
      expect(read(plain)).toEqual({ body: [{ text: 'Hello' }], files: ['mail.txt'] })
      expect(read(text('enriched; name="mail.etf"', '<bold>Hello</bold>'))).toEqual({ body: [{ text: 'Hello' }], files: ['mail.etf'] })
      expect(read(multi('mixed', html))).toEqual({ body: [{ html: '<p>Hello</p>' }], files: ['mail.html'] })
      const { blocks } = await open(latin1(['Subject: x', ...html].join('\r\n')), 'a.eml')
      expect(allText(blocks)).toContain('Hello')
    })

    test('is listed all the same: a file that was sent without a text can be saved', async () => {
      const csv = text('plain; name="sales.csv"', 'month,sales\r\nJanuary,10')
      const { engine, blocks, info } = await open(latin1(['Subject: x', ...csv].join('\r\n')), 'a.eml')
      expect(allText(blocks)).toContain('January,10')
      expect((info as any).mail.attachments).toEqual([{ name: 'sales.csv', type: 'text/plain', size: 23 }])
      expect(await ((await engine.call('mail.attachment', [0])) as Blob).text()).toBe('month,sales\r\nJanuary,10')
      expect(read(multi('mixed', csv, text('plain', 'See the table.')))).toEqual({ body: [{ text: 'month,sales\r\nJanuary,10' }, { text: 'See the table.' }], files: ['sales.csv'] })
    })

    test('is the message where it is the first text, with files and a footer after it', () => {
      expect(read(multi('mixed', html, pdf))).toEqual({ body: [{ html: '<p>Hello</p>' }], files: ['mail.html', 'invoice.pdf'] })
      expect(read(multi('mixed', pdf, plain))).toEqual({ body: [{ text: 'Hello' }], files: ['invoice.pdf', 'mail.txt'] })
      expect(read(multi('mixed', html, text('plain', 'To leave the list, write to us.')))).toEqual({ body: [{ html: '<p>Hello</p>' }, { text: 'To leave the list, write to us.' }], files: ['mail.html'] })
      expect(read(multi('related', html, ['Content-Type: image/png; name="logo.png"', 'Content-ID: <logo>', '', 'x']))).toEqual({ body: [{ html: '<p>Hello</p>' }], files: ['mail.html', 'logo.png'] })
    })

    test('is the message where every form of it has a name: the richest one; both are listed', () => {
      expect(read(multi('alternative', plain, html))).toEqual({ body: [{ html: '<p>Hello</p>' }], files: ['mail.html', 'mail.txt'] })
      expect(read(multi('alternative', html, plain))).toEqual({ body: [{ html: '<p>Hello</p>' }], files: ['mail.html', 'mail.txt'] })
      expect(read(multi('alternative', plain, pdf))).toEqual({ body: [{ text: 'Hello' }], files: ['mail.txt', 'invoice.pdf'] })
      expect(read(multi('mixed', multi('alternative', plain, multi('related', html, pdf)), pdf)).body).toEqual([{ html: '<p>Hello</p>' }])
    })

    test('is a file beside a text without one in a multipart/alternative, also in a form that holds nothing but files', () => {
      const note = text('plain', 'See the notes.')
      const notes = text('plain; name="notes.txt"', 'One, two')
      const whole = { body: [{ text: 'See the notes.' }], files: ['invoice.pdf', 'notes.txt'] }
      expect(read(multi('alternative', note, multi('mixed', pdf, notes)))).toEqual(whole)
      expect(read(multi('alternative', multi('mixed', pdf, notes), note))).toEqual(whole)
      expect(read(multi('alternative', multi('mixed', note, pdf), html))).toEqual({ body: [{ text: 'See the notes.' }], files: ['invoice.pdf', 'mail.html'] })
    })

    test('in a signed message, an attached one and one from Apple Mail', () => {
      expect(read(multi('signed', html, ['Content-Type: application/pkcs7-signature; name=smime.p7s', '', 'MIAG']))).toEqual({ body: [{ html: '<p>Hello</p>' }], files: ['mail.html'] })
      const p7m = ['Content-Type: application/pkcs7-mime; smime-type=signed-data; name=smime.p7m', 'Content-Transfer-Encoding: base64', '', b64(signedData(latin1(html.join('\r\n'))))]
      expect(read(p7m)).toEqual({ body: [{ html: '<p>Hello</p>' }], files: ['mail.html'] })
      const inner = readEml(latin1(['Subject: Fw', ...multi('mixed', text('plain', 'See below.'), ['Content-Type: message/rfc822', '', 'Subject: x', ...html])].join('\r\n')))
      expect(inner.attachments[0].message).toMatchObject({ subject: 'x', body: [{ html: '<p>Hello</p>' }], attachments: [{ name: 'mail.html' }] })
      const apple = ['Subject: x', ...html].join('\n')
      expect(readEmlx(latin1(`${apple.length}\n${apple}<plist/>`)).body).toEqual([{ html: '<p>Hello</p>' }])
    })

    test('is a file after another text, and everywhere when the message says so', () => {
      const note = text('plain', 'See the page.')
      expect(read(multi('mixed', note, html, plain))).toEqual({ body: [{ text: 'See the page.' }], files: ['mail.html', 'mail.txt'] })
      expect(read(multi('alternative', note, html))).toEqual({ body: [{ text: 'See the page.' }], files: ['mail.html'] })
      for (const how of ['attachment', 'attachment; filename="mail.html"', 'x-other']) expect(read(text('html; name="mail.html"', '<p>Hello</p>', `Content-Disposition: ${how}`))).toEqual({ body: [], files: ['mail.html'] })
      expect(read(multi('mixed', text('csv; name="q3.csv"', 'a,b')))).toEqual({ body: [], files: ['q3.csv'] })
    })
  })

  test('emlx: the length line and the property list after the message are left out', () => {
    const msg = 'From: a@x.org\nSubject: Apple\n\nBody.\n'
    const m = readEmlx(latin1(`${msg.length}\n${msg}<?xml version="1.0"?><plist><dict/></plist>`))
    expect(m.subject).toBe('Apple')
    expect(m.body).toEqual([{ text: 'Body.\n' }])
  })
})

describe('mail: lists of an HTML body', () => {
  test('a numbered list starts at its start number, and goes on after a list inside it', async () => {
    const html = '<ol><li>one</li><li>two</li></ol><p>Later:</p><ol><li>alpha</li></ol><ol start="7"><li>seven<ul><li>in</li></ul></li><li>eight</li></ol>'
    const { blocks } = await open(eml(['Subject: s', 'Content-Type: text/html; charset=utf-8'], html), 'a.eml')
    expect(paras(blocks).filter((p) => p.marker).map((p) => `${p.marker!.text} ${textOf(p)}`)).toEqual(['1. one', '2. two', '1. alpha', '7. seven', '◦ in', '8. eight'])
  })

  const listed = async (html: string) => {
    const { blocks } = await open(eml(['Subject: s', 'Content-Type: text/html; charset=utf-8'], html), 'a.eml')
    const said = (bs: Block[]): string[] => bs.flatMap((b) => (b.t === 'p' ? (b.marker ? [`${b.marker.text} ${textOf(b)}`] : []) : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => said(c.blocks))) : []))
    return said(blocks)
  }

  test('start 0 is kept; a blank start, or one that is no number, is no start', async () => {
    expect(await listed('<ol start="0"><li>a</li><li>b</li></ol>')).toEqual(['0. a', '1. b'])
    for (const start of ['', '  ', 'x', '2.5']) expect(await listed(`<ol start="${start}"><li>a</li></ol>`)).toEqual(['1. a'])
  })

  test('a nested list has its own start, and a list in a table cell has one too', async () => {
    expect(await listed('<ol><li>a<ol start="4"><li>x</li></ol></li><li>b</li></ol>')).toEqual(['1. a', '4. x', '2. b'])
    expect(await listed('<table><tr><td><ol start="3"><li>c<ul><li>in</li></ul></li><li>d</li></ol></td></tr></table>')).toEqual(['3. c', '◦ in', '4. d'])
  })

  test('an item without text of its own is counted, at the start of the body too', async () => {
    for (const before of ['', '<p>p</p>']) {
      const inner = await listed(`${before}<ol><li><ol><li>s</li><li>t</li></ol></li><li>b</li></ol>`)
      expect(inner.slice(-3)).toEqual(['1. s', '2. t', '2. b'])
    }
    // no empty item is shown for what starts the body
    expect(await listed('<ol start="5"><li></li><li><h3>H</h3><ol><li>s</li></ol></li><li>b</li></ol>')).toEqual(['1. s', '7. b'])
    expect(await listed('<table><tr><td><ol><li><ol><li>s</li></ol></li><li>b</li></ol></td></tr></table>')).toEqual(['1. s', '2. b'])
  })

  test('a paragraph first in a list item is the item’s text, and a nested item is a level deeper', async () => {
    const { blocks } = await open(eml(['Subject: s', 'Content-Type: text/html; charset=utf-8'], '<ul><li><p>one</p><ul><li><p>in</p></li></ul></li><li><div>two</div></li></ul>'), 'a.eml')
    expect(paras(blocks).filter((p) => p.marker).map((p) => [p.ilvl, textOf(p)])).toEqual([[0, 'one'], [1, 'in'], [0, 'two']])
  })
})

describe('mail: Outlook items', () => {
  test('the sample: sender, recipients by type, sent time, importance, HTML body, attachments in order, the attached item', () => {
    const m = readMsg(sampleMsg())
    expect(m.subject).toBe('Contract renewal – signed copy')
    expect(m.from).toEqual([{ name: 'Jonas Weber', addr: 'jonas@example.com' }])
    expect(m.to).toEqual([{ name: 'Ana Martínez', addr: 'ana@example.org' }])
    expect(m.cc).toEqual([{ name: 'Legal', addr: 'legal@example.org' }])
    expect(m.date?.toISOString()).toBe('2026-11-20T15:42:00.000Z')
    expect(m.importance).toBe('high')
    expect('html' in m.body[0]).toBe(true)
    expect(m.attachments.map((a) => [a.name, a.hidden ?? false, !!a.message])).toEqual([
      ['contract-signed.pdf', false, false],
      ['signature.png', true, false],
      ['Original request.msg', false, true],
    ])
    expect(m.attachments[2].message).toMatchObject({ subject: 'Contract renewal', body: [{ text: expect.stringContaining('signed renewal') }] })
  })

  test('an Exchange sender has no address to show; recipients from the display strings when there are no recipient storages', () => {
    const m = readMsg(msgFile({ subject: 'x', fromName: 'Pat', fromExchange: '/O=EXCHANGELABS/OU=GROUP/CN=RECIPIENTS/CN=PAT', extra: { 0x0e04: { str: 'Ann Lee; Bob' } } }))
    expect(m.from).toEqual([{ name: 'Pat', addr: '' }])
    expect(m.to).toEqual([
      { name: 'Ann Lee', addr: '' },
      { name: 'Bob', addr: '' },
    ])
  })

  test('message classes other than a note are said; a compound file that is no Outlook item is not one', () => {
    expect(readMsg(msgFile({ subject: 'Sync', messageClass: 'IPM.Schedule.Meeting.Request' })).itemClass).toBe('IPM.Schedule.Meeting.Request')
    expect(readMsg(msgFile({ subject: 'x' })).itemClass).toBeUndefined()
    expect(isMsg(sampleMsg())).toBe(true)
    expect(isMsg(writeCfb({ WordDocument: new Uint8Array(512) }))).toBe(false)
    expect(isMsg(latin1('not a compound file'))).toBe(false)
  })

  test('recipients by kind: the sender’s own row is none of them; how it was delivered does not change the kind', () => {
    const m = readMsg(
      msgFile({
        subject: 'Kinds',
        recipients: [
          { name: 'Me', smtp: 'me@x.org', type: 0 },
          { name: 'To', smtp: 'to@x.org' },
          { name: 'Cc', smtp: 'cc@x.org', type: 0x10000002 },
          { name: 'Bcc', smtp: 'bcc@x.org', type: 3 },
          { name: 'Odd', smtp: 'odd@x.org', type: 7 },
        ],
      }),
    )
    expect(m.to).toEqual([{ name: 'To', addr: 'to@x.org' }])
    expect(m.cc).toEqual([{ name: 'Cc', addr: 'cc@x.org' }])
    expect(m.bcc).toEqual([{ name: 'Bcc', addr: 'bcc@x.org' }])
  })

  test('an S/MIME item: signed only, its message is read from smime.p7m; encrypted, it says so', () => {
    const inner = latin1('Content-Type: text/html\r\n\r\n<p>Signed in Outlook.</p>')
    const signed = readMsg(msgFile({ subject: 'Signed', messageClass: 'IPM.Note.SMIME', attachments: [{ name: 'smime.p7m', mime: 'application/pkcs7-mime', data: signedData(inner) }] }))
    expect(signed.encrypted).toBeUndefined()
    expect(signed.body).toEqual([{ html: '<p>Signed in Outlook.</p>' }])
    expect(signed.attachments).toEqual([])
    const secret = readMsg(msgFile({ subject: 'Secret', messageClass: 'IPM.Note.SMIME', attachments: [{ name: 'smime.p7m', mime: 'application/pkcs7-mime', data: Uint8Array.of(0x30, 0x80, 1, 2, 3) }] }))
    expect(secret.encrypted).toBe(true)
    expect(secret.attachments.map((a) => a.name)).toEqual(['smime.p7m'])
  })

  test('hostile or odd items: a stream that says it is larger than the file, an attached item named by its subject, S/MIME with nothing inside', () => {
    // the plain-text body's stream says 4 GB: read as far as the file goes
    const big = msgFile({ subject: 'Big', body: 'x'.repeat(5000) })
    const name = Uint8Array.from('__substg1.0_1000001F', (c) => c.charCodeAt(0)).reduce((a: number[], b) => (a.push(b, 0), a), [])
    let at = -1
    for (let i = 0; at < 0 && i + name.length <= big.length; i++) if (name.every((b, k) => big[i + k] === b)) at = i
    expect(at).toBeGreaterThan(0)
    new DataView(big.buffer).setUint32(at + 120, 0xfffffff0, true)
    expect(readMsg(big).body).toEqual([{ text: 'x'.repeat(5000) }])
    // an attached item with no name: its subject, as a file name
    const unnamed = readMsg(msgFile({ subject: 'Fwd', attachments: [{ name: '', message: { subject: 'Re: a/b\tc' } }] }))
    expect(unnamed.attachments[0].name).toBe('Re: a_b c.msg')
    // signed, and nothing in it to show: the item as Outlook has it, smime.p7m to be saved
    const empty = latin1('Content-Type: multipart/mixed; boundary=x\r\n\r\n')
    const shown = readMsg(msgFile({ subject: 'Signed', messageClass: 'IPM.Note.SMIME', body: 'Shown by Outlook', attachments: [{ name: 'smime.p7m', mime: 'application/pkcs7-mime', data: signedData(empty) }] }))
    expect([shown.body, shown.attachments.map((a) => a.name), shown.encrypted]).toEqual([[{ text: 'Shown by Outlook' }], ['smime.p7m'], undefined])
  })

  test('an item signed in clear: its attachments are those of the message it carries whole (multipart/signed)', () => {
    const whole = latin1(
      [
        'Content-Type: multipart/signed; protocol="application/x-pkcs7-signature"; boundary=s',
        '',
        '--s',
        'Content-Type: multipart/mixed; boundary=m',
        '',
        '--m',
        'Content-Type: text/plain',
        '',
        'Body.',
        '--m',
        'Content-Type: application/pdf; name="report.pdf"',
        'Content-Disposition: attachment; filename="report.pdf"',
        'Content-Transfer-Encoding: base64',
        '',
        b64(latin1('%PDF-1.4 x')),
        '--m--',
        '--s',
        'Content-Type: application/x-pkcs7-signature; name=smime.p7s',
        '',
        'MIAG',
        '--s--',
      ].join('\r\n'),
    )
    const m = readMsg(msgFile({ subject: 'Signed', messageClass: 'IPM.Note.SMIME.MultipartSigned', html: '<p>Body.</p>', attachments: [{ name: 'smime.p7m', mime: 'multipart/signed', data: whole }] }))
    expect(m.body).toEqual([{ html: '<p>Body.</p>' }])
    expect(m.attachments.map((a) => [a.name, a.type, binary(a.data!)])).toEqual([['report.pdf', 'application/pdf', '%PDF-1.4 x']])
    expect(m.encrypted).toBeUndefined()
  })

  test('8-bit strings in the message code page, else its language’s; the HTML in the Internet code page (Apache POI reads them so)', () => {
    const cp1252 = latin1('Subject \xf6\xe4\xfc Subject')
    // the Internet code page says UTF-8: the strings are still the message's (Outlook's way)
    const utf8Internet = readMsg(msgFile({ extra: { 0x0037: { ansi: cp1252 }, 0x1000: { ansi: latin1('Body \xf6\xe4\xfc') }, 0x3ffd: { long: 1252 }, 0x3fde: { long: 65001 } } }))
    expect([utf8Internet.subject, utf8Internet.body]).toEqual(['Subject öäü Subject', [{ text: 'Body öäü' }]])
    // HTML bytes in the Internet code page, the subject in the message's
    const html = readMsg(msgFile({ extra: { 0x0037: { ansi: cp1252 }, 0x1013: { bin: latin1('<p>\xe0\xe2\xf2</p>') }, 0x3ffd: { long: 1252 }, 0x3fde: { long: 1251 } } }))
    expect([html.subject, html.body]).toEqual(['Subject öäü Subject', [{ html: '<p>авт</p>' }]])
    // no code page: the language's (Russian: Windows-1251)
    const russian = readMsg(msgFile({ extra: { 0x0037: { ansi: latin1('\xe0\xe2\xf2') }, 0x3ff1: { long: 1049 } } }))
    expect(russian.subject).toBe('авт')
    expect([lcidCodepage(0x0804), lcidCodepage(0x0404), lcidCodepage(1041), lcidCodepage(1045), lcidCodepage(0x0c1a), lcidCodepage(1033)]).toEqual([936, 950, 932, 1250, 1251, 1252])
  })
})

describe('mail: Outlook RTF bodies', () => {
  const htmlRtf = String.raw`{\rtf1\ansi\ansicpg1252\fromhtml1 \deff0{\fonttbl{\f0\fswiss\fcharset0 Arial;}}` +
    String.raw`{\*\htmltag19 <html>}{\*\htmltag34 <head>}{\*\htmltag41 </head>}{\*\htmltag50 <body>}` +
    String.raw`\htmlrtf {\htmlrtf0{\*\htmltag64 <p>}Caf\'e9 荤?5 {\*\htmltag84 <b>}bold{\*\htmltag92 </b>}` +
    String.raw`\htmlrtf\par\htmlrtf0{\*\htmltag72 </p>}\htmlrtf }\htmlrtf0{\*\htmltag58 </body>}{\*\htmltag27 </html>}}`

  test('compressed RTF: LZFu (literal runs, the end reference) and uncompressed (MELA)', () => {
    const rtf = latin1(htmlRtf)
    expect(new TextDecoder().decode(decompressRtf(compressRtf(rtf)))).toBe(htmlRtf)
    expect(new TextDecoder().decode(decompressRtf(compressRtf(rtf, 'MELA')))).toBe(htmlRtf)
    // references into the initial dictionary: "{\rtf1\ansi\mac" is its first 15 bytes (offset 0, length 15)
    const head = new Uint8Array(16)
    new DataView(head.buffer).setUint32(4, 15, true)
    new DataView(head.buffer).setUint32(8, 0x75465a4c, true)
    const ref = Uint8Array.from([0x03, 0x00, 0x0d, 0x0c, 0xf0])
    new DataView(head.buffer).setUint32(0, ref.length + 12, true)
    const out = decompressRtf(new Uint8Array([...head, ...ref]))
    expect(new TextDecoder().decode(out)).toBe('{\\rtf1\\ansi\\mac')
    expect(() => decompressRtf(new Uint8Array(4))).toThrow()
  })

  test('the HTML an RTF body wraps: its tags, its text in the code page and \\u, the RTF-only text left out', () => {
    const r = unwrapRtf(latin1(htmlRtf))
    expect('html' in r && r.html.replace(/\s+/g, ' ')).toBe('<html><head></head><body><p>Café €5 <b>bold</b></p></body></html>')
  })

  test('plain text wrapped (\\fromtext) and RTF of its own', () => {
    expect(unwrapRtf(latin1(String.raw`{\rtf1\ansi\fromtext{\fonttbl{\f0 Courier;}}Line one\par Line two}`))).toEqual({ text: 'Line one\nLine two' })
    expect('rtf' in unwrapRtf(latin1(String.raw`{\rtf1\ansi Plain {\b rich} text}`))).toBe(true)
  })

  test('an item whose body is only compressed RTF: the wrapped HTML is shown; RTF of its own is converted with the header around it', async () => {
    const wrapped = await open(msgFile({ subject: 'From RTF', rtf: compressRtf(latin1(htmlRtf)) }), 'r.msg')
    expect(allText(wrapped.blocks)).toContain('Café €5 bold')
    const own = await open(msgFile({ subject: 'Rich', fromName: 'Ann', body: 'fallback', rtf: compressRtf(latin1(String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}Some {\b bold} words\par}`)) }), 'own.msg')
    const ps = paras(own.blocks)
    expect(textOf(ps[0])).toBe('Rich')
    expect(tables(own.blocks)[0].rows[0].cells.map((c) => c.blocks.map(textOf).join(''))).toEqual(['From', 'Ann'])
    const body = ps.find((p) => textOf(p) === 'Some bold words')!
    expect(body.runs.find((r) => r.t === 'text' && r.text === 'bold')).toMatchObject({ s: { b: true } })
  })
})

describe('mail: the document', () => {
  test('opened by the engine: read-only, the attachments listed and saved; the pictures the body shows are not', async () => {
    const { engine, info, blocks } = await open(sampleEml(), 'sample.eml')
    expect(info).toMatchObject({ kind: 'docx', from: 'eml', mail: { subject: 'Quarterly review – agenda', attachments: [{ name: 'q3-figures.csv', type: 'text/csv', size: 66 }] } })
    const header = tables(blocks)[0]
    expect(header.rows.map((r) => textOf(r.cells[0].blocks[0] as Paragraph))).toEqual(['From', 'Sent', 'To', 'Cc', 'Attachments'])
    // the logo is a picture of the body, at the size the HTML gives
    const img = paras(blocks).flatMap((p) => p.runs).find((r) => r.t === 'img')
    expect(img).toMatchObject({ t: 'img', w: 90, h: 30 })
    // a mailto: link on each address
    expect(paras(header.rows[0].cells[1].blocks).flatMap((p) => p.runs).some((r) => r.t === 'text' && r.href === 'mailto:ana@example.org')).toBe(true)
    // the agenda table keeps its lines and the shading of its header row
    const agenda = tables(blocks)[1]
    expect(agenda.rows[0].cells.map((c) => c.shd)).toEqual(['#e8eef9', '#e8eef9', '#e8eef9'])
    const csv = (await engine.call('mail.attachment', [0])) as Blob
    expect(await csv.text()).toStartWith('Quarter,Revenue')
    expect(csv.type).toBe('text/csv')
    await expect(engine.call('mail.attachment', [5])).rejects.toThrow('No such attachment')
  })

  test('the header in the host’s words and locale', async () => {
    const { blocks } = await open(sampleMsg(), 'sample.msg', { mail: { texts: { from: 'Von', sent: 'Gesendet', item: { report: 'Bericht' } }, locale: 'de-DE' } })
    const text = allText(blocks)
    expect(text).toContain('Von | Jonas Weber')
    expect(text).toContain('Gesendet | Freitag, 20. November 2026')
    // the words not given stay English
    expect(text).toContain('To | Ana Martínez')
  })

  test('remote pictures are left out and said; links that run script are not links', async () => {
    const m = eml(['From: a@x.org', 'Subject: Web', 'Content-Type: text/html'], '<p><img src="https://t.example/p.gif"><img src=//cdn.example/x.png>Hi <a href="javascript:alert(1)">there</a></p>')
    const { blocks } = await open(m, 'web.eml')
    const text = allText(blocks)
    expect(text).toContain('Pictures from the web are not shown')
    expect(paras(blocks).flatMap((p) => p.runs).some((r) => r.t === 'img')).toBe(false)
    expect(paras(blocks).flatMap((p) => p.runs).some((r) => r.t === 'text' && r.href)).toBe(false)
  })

  test('a plain-text body: a paragraph per line, web addresses linked, quoted lines grey', async () => {
    const { blocks } = await open(eml(['From: a@x.org', 'Subject: Text'], 'See https://example.org/a.\r\n> earlier\r\nEnd'), 'text.eml')
    const body = paras(blocks).slice(-3)
    expect(body.map(textOf)).toEqual(['See https://example.org/a.', '> earlier', 'End'])
    expect(body[0].runs.find((r) => r.t === 'text' && r.href)).toMatchObject({ text: 'https://example.org/a' })
    expect(body[1].runs[0]).toMatchObject({ s: { color: '#595959' } })
  })

  test('a picture the body names: drawn by what its bytes are, whatever type it is given; one that cannot be drawn stays an attachment', async () => {
    // (a JPEG too short to say its size, and no size in the HTML)
    const odd = Uint8Array.of(0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0)
    const m = eml(
      ['From: a@x.org', 'Subject: Pictures', 'Content-Type: multipart/related; boundary=r'],
      [
        '--r',
        'Content-Type: text/html',
        '',
        '<p>A<img src="cid:ok">B<img src="cid:odd">C</p>',
        '--r',
        'Content-Type: application/octet-stream"onerror="x; name=ok.dat',
        'Content-ID: <ok>',
        'Content-Transfer-Encoding: base64',
        '',
        b64(png(12, 8)),
        '--r',
        'Content-Type: image/jpeg; name=odd.jpg',
        'Content-ID: <odd>',
        'Content-Transfer-Encoding: base64',
        '',
        b64(odd),
        '--r--',
      ].join('\r\n'),
    )
    const { info, blocks } = await open(m, 'pictures.eml')
    const pictures = paras(blocks).flatMap((p) => p.runs).filter((r) => r.t === 'img')
    // (12 × 8 px, its own size, in points)
    expect(pictures).toMatchObject([{ t: 'img', w: 9, h: 6 }])
    // the one drawn is not listed; the one that is not can still be saved
    expect((info as any).mail.attachments.map((a: { name: string }) => a.name)).toEqual(['odd.jpg'])
    expect(allText(blocks)).toContain('Attachments | odd.jpg')
  })

  test('tables of an HTML body: no lines for a border of no width; a cell merged both ways goes on below as wide as it is', async () => {
    const html = [
      '<table style="border:0px"><tr><td colspan=2 rowspan=2>A</td><td>B</td></tr><tr><td>C</td></tr><tr><td>D</td><td>E</td><td>F</td></tr></table>',
      '<table style="border: 0 none"><tr><td>none</td></tr></table>',
      '<table style="border: 0.5pt solid #000"><tr><td>thin</td></tr></table>',
    ].join('')
    const { docx } = await openMail(eml(['From: a@x.org', 'Subject: Tables', 'Content-Type: text/html'], html), 'eml')
    const xml = await (await ZipArchive.open(new BlobSource(docx))).text('word/document.xml')
    // (the first table of the document is the header's)
    const [, , layout, none, thin] = xml.split('<w:tbl>')
    expect(layout).toContain('<w:top w:val="nil"/>')
    expect(none).toContain('<w:top w:val="nil"/>')
    expect(thin).toContain('<w:top w:val="single"')
    // the second row: one cell under the merged one, of its two columns, then "C"
    const rows = layout.split('<w:tr>').slice(1)
    expect(rows[0]).toContain('<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>')
    expect(rows[1].match(/<w:tc>/g)!.length).toBe(2)
    expect(rows[1]).toMatch(/<w:tcPr><w:tcW w:w="\d+" w:type="dxa"\/><w:gridSpan w:val="2"\/><w:vMerge\/><\/w:tcPr>/)
    expect(layout.match(/<w:vMerge\/>/g)!.length).toBe(1)
  })

  test('a newsletter: its one-column layout tables are read as their content, the tables inside as tables; box colors stay off dark text', async () => {
    const html = [
      '<table width="100%" bgcolor="#eeeeee"><tr><td></td><td>',
      '<table bgcolor="#ffffff"><tr><td style="background:#1c1d1f;color:#ffffff">Your order</td></tr>',
      '<tr><td bgcolor="#333333"><span style="color:#ffffff">Sale</span></td></tr>',
      '<tr><td><p>Hello there</p>',
      '<table><tr><th>Item</th><th>Price</th></tr><tr><td>Course<table><tr><td>Start</td></tr></table></td><td>10.99</td></tr></table>',
      '</td></tr></table>',
      '</td><td></td></tr></table>',
    ].join('')
    const { blocks } = await open(eml(['From: a@x.org', 'Subject: News', 'Content-Type: text/html'], html), 'news.eml')
    const body = blocks.slice(blocks.findIndex((b) => b.t === 'p' && textOf(b) === 'Your order'))
    // the layout tables are gone: the banner and the greeting are paragraphs; the table of two columns is a table
    expect(body.map((b) => (b.t === 'tbl' ? `table ${b.rows.length}x${b.rows[0].cells.length}` : textOf(b)))).toEqual(['Your order', 'Sale', 'Hello there', 'table 2x2'])
    // light text keeps its box's dark background; dark text has none of the grey page or the white box
    const runs = paras(body).flatMap((p) => p.runs).filter((r) => r.t === 'text')
    expect(runs.find((r) => r.text === 'Your order')).toMatchObject({ s: { color: '#ffffff', shd: '#1c1d1f' } })
    // (a box's `bgcolor` as its style)
    expect(runs.find((r) => r.text === 'Sale')).toMatchObject({ s: { color: '#ffffff', shd: '#333333' } })
    expect(runs.find((r) => r.text === 'Hello there')!.s.shd).toBeUndefined()
  })

  test('the text stands where the message puts it: text-align, align, <center>, in cells too (#1363)', async () => {
    const show = (b: Block): unknown => (b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map(show).join('/'))) : `${(b as Paragraph).ps.align ?? ''}:${textOf(b)}`)
    const read = async (html: string) => {
      const { blocks } = await open(eml(['From: a@x.org', 'Subject: S', 'Content-Type: text/html'], `<p>FROM HERE</p>${html}`), 'a.eml')
      return blocks.slice(blocks.findIndex((b) => b.t === 'p' && textOf(b) === 'FROM HERE') + 1).map(show)
    }
    expect(await read('<p style="text-align:center">a</p><p align="right">b</p><center>c<p>d</p></center><div align=justify>e</div><p style="text-align:end">f</p>g')).toEqual(['center:a', 'right:b', 'center:c', 'center:d', 'justify:e', 'right:f', ':g'])
    expect(await read('<center><h2>h</h2><ul><li>i</li></ul><p align=left>j</p></center>k')).toEqual(['center:h', 'center:i', 'left:j', ':k'])
    expect(await read('<table><tr><th>Item</th><th align=left>Price</th></tr><tr><td>Chair</td><td style="text-align:right">1</td></tr><tr align=center><td>Desk</td><td align="right">2</td></tr></table>')).toEqual([
      [['center:Item', 'left:Price'], [':Chair', 'right:1'], ['center:Desk', 'right:2']],
    ])
    // the cells of a table that lays the page out; a table's own `align` moves the table, not its text
    expect(await read('<table align=center width=600><tr><td align=center><table><tr><td>x</td></tr></table>under</td></tr><tr><td style="text-align:right">foot</td></tr></table>after')).toEqual([[[':x']], 'center:under', 'right:foot', ':after'])
  })

  test('in a message with a doctype a table goes on as the text around it is aligned, in one without it starts anew, as in a browser', async () => {
    for (const [doctype, align] of [['', undefined], ['<!DOCTYPE html>', 'center'], ['\r\n<!-- made by hand --><!doctype HTML PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN">', 'center']] as const) {
      const { blocks } = await open(eml(['From: a@x.org', 'Subject: S', 'Content-Type: text/html'], `${doctype}<html><body><center><table><tr><td>a</td><td>b</td></tr></table></center></body></html>`), 'a.eml')
      const cell = tables(blocks).at(-1)!.rows[0].cells[0].blocks[0] as Paragraph
      expect([textOf(cell), cell.ps.align]).toEqual(['a', align])
    }
  })

  test('tables of a body as Word reads them: two in a row kept apart, one of no rows left out, an equation in a cell declared', async () => {
    const html = '<table border=1><tr><td>a</td></tr></table><table></table><table border=1><tr><td>b <math><annotation encoding="application/x-tex">x^2</annotation></math></td></tr></table>'
    const { docx } = await openMail(eml(['From: a@x.org', 'Subject: Tables', 'Content-Type: text/html'], html), 'eml')
    const xml = await (await ZipArchive.open(new BlobSource(docx))).text('word/document.xml')
    expect(xml).toContain('xmlns:m=')
    expect(xml).toContain('<m:oMath')
    // (the first table is the header's)
    const body = xml.slice(xml.indexOf('</w:tbl>') + 8)
    expect(body.match(/<w:tbl>/g)!.length).toBe(2)
    expect(body).toMatch(/<\/w:tbl><w:p><w:pPr>[^]*?<\/w:p><w:tbl>/)
  })

  test('an RTF body: the pictures of a message attached to it, which its document cannot hold, stay listed', async () => {
    const inner = { subject: 'Inner', html: '<p>Logo <img src="cid:logo"></p>', attachments: [{ name: 'logo.png', mime: 'image/png', cid: 'logo', data: png(4, 4) }] }
    const item = msgFile({ subject: 'Rich', body: 'fallback', rtf: compressRtf(latin1(String.raw`{\rtf1\ansi Some words\par}`)), attachments: [{ name: 'Inner.msg', message: inner }] })
    const { docx } = await openMail(item, 'msg')
    const xml = await (await ZipArchive.open(new BlobSource(docx))).text('word/document.xml')
    expect(xml).toContain('Some words')
    expect(xml).toContain('logo.png')
  })

  test('found by its content (no name, a MIME type), not mistaken: web pages saved as MHTML, other text', () => {
    const head = latin1('Received: from x\r\nFrom: a@x.org\r\nTo: b@y.org\r\nSubject: s\r\n\r\nbody')
    expect(mailTextFormat(undefined, '', head)).toBe('eml')
    expect(mailTextFormat('download', 'message/rfc822', latin1('junk'))).toBe('eml')
    expect(mailTextFormat('page.mht', '', head)).toBe(null)
    expect(mailTextFormat(undefined, '', latin1('From: <Saved by Blink>\r\nSnapshot-Content-Location: https://x\r\nSubject: p\r\nMIME-Version: 1.0\r\n\r\n'))).toBe(null)
    expect(mailTextFormat(undefined, '', latin1('Name: value\r\nOther: thing\r\n'))).toBe(null)
  })

  test('damaged or odd files: no crash, a message that says so', async () => {
    await expect(open(latin1('garbage'), 'x.msg')).rejects.toThrow('not an Outlook message')
    // (some programs save Internet messages as .msg)
    const mime = await open(eml(['From: a@x.org', 'To: b@y.org', 'Subject: Saved as msg'], 'Body'), 'saved.msg')
    expect(mime.info.from).toBe('eml')
    // a damaged compound file
    const msg = sampleMsg()
    await expect(open(msg.subarray(0, 600), 'cut.msg')).rejects.toThrow()
    // an empty .eml is an empty message
    const empty = await open(new Uint8Array(0), 'empty.eml')
    expect(allText(empty.blocks)).toContain('(no subject)')
  })

  test('pictures: the size of PNG, GIF, JPEG and BMP read from their bytes', async () => {
    expect(pictureSize(png(7, 3))).toEqual({ w: 7, h: 3 })
    expect(pictureSize(latin1('GIF89a\x05\x00\x04\x00' + '\0'.repeat(30)))).toEqual({ w: 5, h: 4 })
    const jpeg = Uint8Array.from([0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0, 0xff, 0xc0, 0, 11, 8, 0, 20, 0, 30, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0])
    expect(pictureSize(jpeg)).toEqual({ w: 30, h: 20 })
    const bmp = new Uint8Array(40)
    bmp.set([0x42, 0x4d])
    new DataView(bmp.buffer).setInt32(18, 9, true)
    new DataView(bmp.buffer).setInt32(22, -6, true)
    expect(pictureSize(bmp)).toEqual({ w: 9, h: 6 })
    // the built document has the PNG as a part of its own
    const { docx } = await openMail(sampleEml(), 'eml')
    const zip = await ZipArchive.open(new BlobSource(docx))
    expect(zip.list().map((e) => e.name)).toContain('word/media/image1.png')
  })
})

describe('an engine opened again', () => {
  test('keeps nothing of the PDF or the message before', async () => {
    const { samplePdf } = await import('./pdf-builder')
    const { readFileSync } = await import('node:fs')
    const eml = new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.eml`))
    const e = new Engine(() => {})
    expect((await e.open(new Blob([(await samplePdf()) as BlobPart]), { name: 'a.pdf' })).kind).toBe('pdf')
    expect((await e.open(new Blob([eml as BlobPart]), { name: 'a.eml' })).kind).toBe('docx')
    // (the PDF before is gone: nothing reads or saves it any more)
    await expect(e.call('pdf.read', [0, 4])).rejects.toThrow()
    expect(await e.call('mail.attachment', [0])).toBeInstanceOf(Blob)
    expect((await e.open(new Blob([(await samplePdf()) as BlobPart]), { name: 'b.pdf' })).kind).toBe('pdf')
    await expect(e.call('mail.attachment', [0])).rejects.toThrow('No such attachment')
    // a message, then a workbook: nothing of the message's document is left to save or read
    const xlsx = new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.xlsx`))
    await e.open(new Blob([eml as BlobPart]), { name: 'c.eml' })
    expect((await e.open(new Blob([xlsx as BlobPart]), { name: 'd.xlsx' })).kind).toBe('xlsx')
    await expect(e.call('docx.start', [])).rejects.toThrow()
    // an open that fails leaves nothing of the file before
    await e.open(new Blob([eml as BlobPart]), { name: 'e.eml' })
    await expect(e.open(new Blob([new TextEncoder().encode('PK\x03\x04 broken')]), { name: 'f.docx' })).rejects.toThrow()
    await Bun.sleep(0)
    await expect(e.call('mail.attachment', [0])).rejects.toThrow()
    await expect(e.call('pdf.read', [0, 4])).rejects.toThrow()
  })
})

describe('long headers and bodies are read once', () => {
  /** the result of `f`, which has to come within a second (the bound is wide: linear code needs a few milliseconds) */
  const quickly = async <T>(f: () => T | Promise<T>): Promise<T> => {
    const from = performance.now()
    const out = await f()
    expect(performance.now() - from).toBeLessThan(1000)
    return out
  }

  // (each of these took the square of its length: 31 s for 200,000 "(")
  test('an address list of many unclosed brackets or comments', async () => {
    for (const c of ['(', '<']) expect(await quickly(() => parseAddresses(c.repeat(200_000)))).toEqual([{ name: '', addr: c.repeat(200_000) }])
    expect(parseAddresses('ann@x.org (Ann) (two), <b@y.com>, c@z.de ()')).toEqual([
      { name: 'Ann', addr: 'ann@x.org' },
      { name: '', addr: 'b@y.com' },
      { name: '', addr: 'c@z.de' },
    ])
  })

  test('a long date header and charset label', async () => {
    const message = `Date: ${'('.repeat(200_000)}\nContent-Type: text/plain; charset="${'*'.repeat(100_000)}\rx"\nSubject: s\n\nbody`
    const msg = await quickly(() => readEml(utf8(message)))
    expect(msg.subject).toBe('s')
  })

  // (the end of the tag was looked for from every "<img": 53 s for 400 kB)
  test('an HTML body of many unclosed pictures, or a long run of spaces after src=', async () => {
    for (const html of ['<img '.repeat(80_000), '<img src=' + ' '.repeat(100_000)]) {
      const bytes = utf8(`Subject: s\nContent-Type: text/html\n\n<p>hi</p>${html}`)
      const out = await quickly(() => openMail(bytes, 'eml'))
      expect(out.info.subject).toBe('s')
    }
  })
})
