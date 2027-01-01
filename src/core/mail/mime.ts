/**
 * Internet messages (.eml; Apple Mail's .emlx): RFC 5322 headers, MIME parts (RFC 2045-2049), encoded words
 * (RFC 2047) and parameters (RFC 2231), read into the message shown. Structure is read on a "binary string" (one
 * character per byte); text is decoded in its part's charset.
 */
import { decode } from '../legacy/rtf/codepage'
import { enclosed, removeEnclosed } from '../scan'
import type { MailAddress, MailAttachment, MailBody, MailMessage } from './types'
import { cleanName } from '../names'

/** parts inside one another, at most (a message attached to a message attached to…) */
const MAX_DEPTH = 32

/** bytes as a string of one character per byte */
export function binary(b: Uint8Array): string {
  let s = ''
  for (let k = 0; k < b.length; k += 0x8000) s += String.fromCharCode(...b.subarray(k, k + 0x8000))
  return s
}

/** a string of one character per byte as its bytes */
export function bytesOf(s: string): Uint8Array {
  const b = new Uint8Array(s.length)
  for (let k = 0; k < s.length; k++) b[k] = s.charCodeAt(k)
  return b
}

/** text in a charset label ("utf-8", "iso-8859-1", "ks_c_5601-1987"…); UTF-8, else Windows-1252, when the label is unknown */
export function decodeCharset(b: Uint8Array, charset: string | undefined): string {
  const label = (charset ?? '').trim().replace(/^["']|["']$/g, '').split('*', 1)[0]
  if (label) {
    // (TextDecoder's "latin1" / "us-ascii" are Windows-1252, as mail clients read them)
    try {
      const d = new TextDecoder(label)
      // ("utf-16" is either byte order, its mark says which: RFC 2781, 4.3; TextDecoder takes the label as little-endian)
      return (d.encoding === 'utf-16le' && b[0] === 0xfe && b[1] === 0xff ? new TextDecoder('utf-16be') : d).decode(b)
    } catch {
      const cp = /^(?:cp|windows-?|ms)(\d{3,5})$/i.exec(label)
      if (cp) return decode(b, Number(cp[1]))
    }
  }
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(b)
  } catch {
    return new TextDecoder('windows-1252').decode(b)
  }
}

/** the charset an HTML document names in its own <meta> (a byte order mark goes before it), for one that comes with no other word on it */
export function metaCharset(b: Uint8Array): string | undefined {
  if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return 'utf-8'
  // (a <meta> in a comment names nothing)
  const head = binary(b.subarray(0, 2048)).replace(/<!--(?:-?>|[^]*?(?:-->|$))/g, '')
  const label = /<meta[^>]+charset\s*=\s*["']?([\w-]+)/i.exec(head)?.[1]
  if (!label) return undefined
  try {
    // (one that could be read as ASCII is not in UTF-16, whatever it says: "unicode" and "ucs-2" are names of it too)
    return new TextDecoder(label).encoding.startsWith('utf-16') ? 'utf-8' : label
  } catch {
    return label
  }
}

export function base64(s: string): Uint8Array {
  let t = s.replace(/[^A-Za-z0-9+/]/g, '')
  if (t.length % 4 === 1) t = t.slice(0, -1)
  t += '='.repeat((4 - (t.length % 4)) % 4)
  try {
    return bytesOf(atob(t))
  } catch {
    return new Uint8Array(0)
  }
}

export function quotedPrintable(s: string): string {
  // (a soft line break is still one with blanks added after it on the way: RFC 2045, 6.7, rule 3)
  return s.replace(/=(?:[ \t]*\r?\n|([0-9A-Fa-f]{2}))/g, (_, h: string | undefined) => (h ? String.fromCharCode(parseInt(h, 16)) : ''))
}

// ---------------------------------------------------------------- headers

export interface Entity {
  /** header names lower-cased → raw values (unfolded, one character per byte), in order */
  headers: [string, string][]
  /** the body, one character per byte */
  body: string
}

/** Splits an entity (a message or a part) into its headers and body. */
export function parseEntity(raw: string): Entity {
  // the blank line: CRLF CRLF, or LF LF in files saved on Unix
  const m = /\r?\n\r?\n/.exec(raw)
  // a part with no header ends its first line at the blank line
  const blank = /^\r?\n/.exec(raw)
  let cut = blank ? 0 : m ? m.index : raw.length
  let after = blank ? blank[0].length : m ? m.index + m[0].length : raw.length
  // a message, or a part, that leaves out the blank line (as RFC 5322 does not allow, and some programs do): the body is
  // where the lines that are no header (no colon, not the continuation of one) start, and no header comes after them.
  // (one with headers after it is a header folded without its blank: left out, as before; an mbox "From " line is not it)
  let first = -1
  for (let p = 0; p < cut; ) {
    const nl = raw.indexOf('\n', p)
    const end = nl < 0 || nl > cut ? cut : nl
    const line = raw.slice(p, end).replace(/\r$/, '')
    if (line && !/^[ \t]/.test(line)) {
      if (/^[!-9;-~]+:/.test(line)) first = -1
      else if (first < 0 && !line.includes(':') && !(p === 0 && line.startsWith('From '))) first = p
    }
    p = end + 1
  }
  if (first >= 0) cut = after = first
  const headers: [string, string][] = []
  for (const line of raw.slice(0, cut).split(/\r?\n(?![ \t])/)) {
    const colon = line.indexOf(':')
    if (colon <= 0) continue
    const name = line.slice(0, colon).trim().toLowerCase()
    if (!/^[!-9;-~]+$/.test(name)) continue
    headers.push([name, line.slice(colon + 1).replace(/\r?\n[ \t]/g, ' ').trim()])
  }
  return { headers, body: raw.slice(after) }
}

/** a header's raw value */
export const header = (e: Entity, name: string) => e.headers.find((h) => h[0] === name)?.[1]

/** 8-bit header text: UTF-8 (RFC 6532), else Windows-1252 */
function eightBit(raw: string): string {
  // (text already, not bytes: an Outlook item's headers, read in its own code page or as Unicode)
  if (/[^\x00-\xff]/.test(raw)) return raw
  // eslint-disable-next-line no-control-regex
  return /[^\x00-\x7f]/.test(raw) ? decodeCharset(bytesOf(raw), undefined) : raw
}

const WORD = /=\?([^?\s]+)\?([BbQq])\?([^?\s]*)\?=/g

/** RFC 2047 encoded words decoded; the space between two of them is dropped, and words of one charset are decoded together (a character may be split between them) */
export function decodeWords(raw: string): string {
  const text = eightBit(raw)
  if (!text.includes('=?')) return text
  let out = ''
  let at = 0
  let pending: { charset: string; bytes: string } | null = null
  const flush = () => {
    if (pending) out += decodeCharset(bytesOf(pending.bytes), pending.charset)
    pending = null
  }
  for (const m of text.matchAll(WORD)) {
    const gap = text.slice(at, m.index)
    if (gap && (!pending || /\S/.test(gap))) {
      flush()
      out += gap
    }
    const charset = m[1].toLowerCase()
    const bytes = m[2].toUpperCase() === 'B' ? binary(base64(m[3])) : quotedPrintable(m[3].replace(/_/g, ' '))
    if (pending && pending.charset === charset) pending.bytes += bytes
    else {
      flush()
      pending = { charset, bytes }
    }
    at = m.index! + m[0].length
  }
  flush()
  return out + text.slice(at)
}

/** a header's value decoded (encoded words), '' when there is none */
export const headerText = (e: Entity, name: string) => decodeWords(header(e, name) ?? '')

/** splits on `sep` outside quotes, comments and angle brackets */
function splitOutside(s: string, sep: string): string[] {
  const out: string[] = []
  let cur = ''
  let quoted = false
  let depth = 0
  let angle = false
  for (let k = 0; k < s.length; k++) {
    const c = s[k]
    if (quoted) {
      if (c === '\\' && k + 1 < s.length) cur += c + s[++k]
      else {
        if (c === '"') quoted = false
        cur += c
      }
      continue
    }
    if (c === '"') quoted = true
    else if (c === '(') depth++
    else if (c === ')' && depth) depth--
    else if (c === '<') angle = true
    else if (c === '>') angle = false
    else if (c === sep && !depth && !angle) {
      out.push(cur)
      cur = ''
      continue
    }
    cur += c
  }
  out.push(cur)
  return out
}

const unquote = (s: string) => (/^".*"$/s.test(s) ? s.slice(1, -1).replace(/\\(.)/g, '$1') : s)

/** An address list ("Ann <ann@x.org>, "Doe, Bob" <bob@y.com>, team: a@z.org, b@z.org;"): its names decoded. */
export function parseAddresses(raw: string): MailAddress[] {
  const out: MailAddress[] = []
  for (let item of splitOutside(eightBit(raw), ',')) {
    // a group: "Team: a@x, b@y;" (its name is left out; "undisclosed-recipients:;" has no address)
    const group = /^[^"<(]*?:/.exec(item)
    if (group && !/^\s*[^\s@]+@/.test(item)) item = item.slice(group[0].length)
    item = item.replace(/;\s*$/, '').trim()
    if (!item) continue
    const angle = enclosed(item, '<', '>')
    let name: string
    let addr: string
    if (angle) {
      addr = item.slice(angle[0] + 1, angle[1]).trim()
      name = (item.slice(0, angle[0]) + item.slice(angle[1] + 1)).trim()
    } else {
      // "ann@x.org (Ann)": the comment is the name
      const comment = enclosed(item, '(', ')')
      addr = removeEnclosed(item, '(', ')').trim()
      name = comment ? item.slice(comment[0] + 1, comment[1]).trim() : ''
    }
    name = decodeWords(unquote(name.replace(/\s+/g, ' ').trim())).trim()
    if (/^mailto:/i.test(addr)) addr = addr.slice(7)
    if (name === addr) name = ''
    if (name || addr) out.push({ name, addr })
  }
  return out
}

/** A structured header ("text/html; charset=utf-8", "attachment; filename*=UTF-8''r%C3%A9sum%C3%A9.pdf"): its value lower-cased and its parameters, RFC 2231 joined and decoded. */
export function parseParams(raw: string | undefined): { value: string; params: Record<string, string> } {
  const [first, ...rest] = splitOutside(raw ?? '', ';')
  const params: Record<string, string> = Object.create(null)
  const pieces: Record<string, { k: number; v: string; enc: boolean }[]> = Object.create(null)
  for (const p of rest) {
    const eq = p.indexOf('=')
    if (eq < 0) continue
    const key = p.slice(0, eq).trim().toLowerCase()
    const v = unquote(p.slice(eq + 1).trim())
    const m = /^([^*]+)(?:\*(\d+))?(\*)?$/.exec(key)
    if (!m) continue
    if (m[2] === undefined && !m[3]) {
      // (non-standard but common: an encoded word in a quoted file name)
      if (!(m[1] in params)) params[m[1]] = decodeWords(v)
      continue
    }
    ;(pieces[m[1]] ??= []).push({ k: Number(m[2] ?? 0), v, enc: !!m[3] })
  }
  for (const [name, list] of Object.entries(pieces)) {
    list.sort((a, b) => a.k - b.k)
    let charset = ''
    let bytes = ''
    list.forEach((p, i) => {
      let v = p.v
      if (p.enc && i === 0) {
        const m = /^([^']*)'[^']*'(.*)$/s.exec(v)
        if (m) {
          charset = m[1]
          v = m[2]
        }
      }
      bytes += p.enc ? v.replace(/%([0-9A-Fa-f]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16))) : v
    })
    // the RFC 2231 form wins over the plain one
    params[name] = decodeCharset(bytesOf(bytes), charset || 'utf-8')
  }
  return { value: first.trim().toLowerCase(), params }
}

/** the day of the month a date is written with, and the first of that month: "31 Feb 2026", "Feb 31 10:00:00 2026", "2026-02-31T10:00:00" */
function dayOf(t: string): { month: string; day: number } | undefined {
  const mail = /^(\d{1,2})[\s-]+([A-Za-z]{3})[a-z]*[\s-]+(\d+)/.exec(t)
  if (mail) return { month: `1 ${mail[2]} ${mail[3]} 00:00:00 GMT`, day: Number(mail[1]) }
  // (the year comes last, after a zone that can look like one: "+0100 2026")
  const c = /^([A-Za-z]{3})[a-z]*\s+(\d{1,2})\b.*?(?<![+-])\b(\d{4})\b/.exec(t)
  if (c) return { month: `1 ${c[1]} ${c[3]} 00:00:00 GMT`, day: Number(c[2]) }
  const iso = /^(\d{4}-\d{2})-(\d{2})/.exec(t)
  return iso ? { month: `${iso[1]}-01T00:00:00Z`, day: Number(iso[2]) } : undefined
}

/** a Date header as a date (RFC 5322 and the obsolete forms browsers read), or undefined */
export function parseDate(raw: string): Date | undefined {
  if (!raw) return undefined
  // "Tue, 3 Nov 2026 09:15:00 +0100 (CET)": the comment and the day name are not needed
  const t = removeEnclosed(raw, '(', ')').replace(/^\s*[A-Za-z]{3},?\s*/, '').trim()
  const d = new Date(t)
  // ("31 Feb" would be read as 3 March: a day its month does not have is no date)
  const said = dayOf(t)
  if (said) {
    const day = new Date(said.month)
    day.setUTCDate(said.day)
    if (day.getUTCDate() !== said.day) return undefined
  }
  return Number.isNaN(d.getTime()) ? undefined : d
}

// ---------------------------------------------------------------- parts

/** what follows the boundary on a delimiter line: "--" on the last one, blanks, the end of the line */
const DELIM_END = /(--)?[ \t]*(?:\r?\n|$)/y
/** the same, or more than belongs on the line (`--b1;`) before the headers of a part; not looked for down a line that has thousands of them */
const LOOSE_END = /(--)?(?:[ \t]*(?:\r?\n|$)|[ \t;][^\r\n]{0,200}\r?\n(?=\s*Content-))/iy

/** the parts of a multipart body: between the boundary's delimiter lines, the preamble and epilogue left out. `loose`: a delimiter may also end a line that other text begins, or have more after it */
export function splitMultipart(body: string, boundary: string, loose = false): string[] {
  const parts: string[] = []
  const delim = '--' + boundary
  let at = -1
  let from = 0
  for (;;) {
    // a delimiter is a line of its own (RFC 2046, 5.1.1): "--b1" is not the line "--b11" of a multipart inside
    let k = body.indexOf(delim, from)
    let end: RegExpExecArray | null = null
    for (; k >= 0; k = body.indexOf(delim, k + 1)) {
      if (!loose && k > 0 && body[k - 1] !== '\n') continue
      const ends = loose ? LOOSE_END : DELIM_END
      ends.lastIndex = k + delim.length
      if ((end = ends.exec(body))) break
    }
    if (k < 0 || !end) {
      // a message cut short: what came after the last delimiter is its last part
      if (at >= 0) parts.push(body.slice(at))
      break
    }
    if (at >= 0) parts.push(body.slice(at, k).replace(/\r?\n$/, ''))
    // the last delimiter, or one the body ends in
    if (end[1] || !end[0].endsWith('\n')) break
    at = k + delim.length + end[0].length
    from = at
  }
  return parts
}

/** a file name as it can be shown and saved: no folders, no line breaks or other control characters, no direction marks */
export function fileName(name: string): string {
  // eslint-disable-next-line no-control-regex
  return cleanName(name).replace(/[\\/]+/g, '_').replace(/[\x00-\x1f\x7f]+/g, ' ').replace(/ {2,}/g, ' ').trim()
}

/** the parts of a multipart; none when it names no boundary */
const partsOf = (e: Entity, params: Record<string, string>): Entity[] => (params.boundary ? splitMultipart(e.body, params.boundary).map(parseEntity) : [])

/** a part's body bytes, its transfer encoding undone */
export function partBytes(e: Entity): Uint8Array {
  const how = (header(e, 'content-transfer-encoding') ?? '').trim().toLowerCase()
  if (how === 'base64') return base64(e.body)
  if (how === 'quoted-printable') return bytesOf(quotedPrintable(e.body))
  return bytesOf(e.body)
}

const SIGNATURE = /^application\/(?:x-)?(?:pkcs7-signature|pgp-signature)$/
/** S/MIME's one part (RFC 8551): a message encrypted, or signed with the message inside ("opaque"), or certificates */
export const PKCS7 = /^application\/(?:x-)?pkcs7-mime$/

/** one BER element at `at`: its tag, where its content is, where the next element starts; null when it does not fit in `limit` */
function berElement(d: Uint8Array, at: number, limit: number, depth: number): { tag: number; start: number; end: number; next: number } | null {
  if (depth > 32 || at + 2 > limit) return null
  const tag = d[at]
  // (tag numbers above 30 take more bytes: none here)
  if ((tag & 0x1f) === 0x1f) return null
  let len = d[at + 1]
  let start = at + 2
  if (len === 0x80) {
    // no length given: its elements, up to the end-of-contents mark (00 00)
    if (!(tag & 0x20)) return null
    for (let p = start; p + 2 <= limit; ) {
      if (d[p] === 0 && d[p + 1] === 0) return { tag, start, end: p, next: p + 2 }
      const e = berElement(d, p, limit, depth + 1)
      if (!e) return null
      p = e.next
    }
    return null
  }
  if (len > 0x80) {
    const n = len & 0x7f
    if (n > 4 || start + n > limit) return null
    len = 0
    for (let k = 0; k < n; k++) len = len * 256 + d[start + k]
    start += n
  }
  return start + len <= limit ? { tag, start, end: start + len, next: start + len } : null
}

/** the bytes of an OCTET STRING, whole or in pieces (a constructed one, as mail programs write long content) */
function berOctets(d: Uint8Array, e: { tag: number; start: number; end: number }, depth: number, out: Uint8Array[]): boolean {
  if (e.tag === 0x04) return out.push(d.subarray(e.start, e.end)) > 0
  if (e.tag !== 0x24) return false
  for (let p = e.start; p < e.end; ) {
    const piece = berElement(d, p, e.end, depth + 1)
    if (!piece || !berOctets(d, piece, depth + 1, out)) return false
    p = piece.next
  }
  return true
}

const OID_SIGNED_DATA = '2a864886f70d010702'

/**
 * The content a CMS SignedData carries (RFC 5652): the message of an S/MIME message signed "opaque", which is not
 * encrypted. Null for anything else: encrypted content, a signature kept apart from its content, damaged bytes.
 * The signature is not checked.
 */
export function signedContent(d: Uint8Array): Uint8Array | null {
  // ContentInfo { contentType, [0] SignedData { version, digestAlgorithms, encapContentInfo { eContentType, [0] eContent } … } }
  const info = berElement(d, 0, d.length, 0)
  if (!info || info.tag !== 0x30) return null
  const oid = berElement(d, info.start, info.end, 1)
  if (!oid || oid.tag !== 0x06 || Array.from(d.subarray(oid.start, oid.end), (b) => b.toString(16).padStart(2, '0')).join('') !== OID_SIGNED_DATA) return null
  const wrap = berElement(d, oid.next, info.end, 1)
  const signed = wrap && wrap.tag === 0xa0 ? berElement(d, wrap.start, wrap.end, 2) : null
  if (!signed || signed.tag !== 0x30) return null
  const version = berElement(d, signed.start, signed.end, 3)
  const algorithms = version && berElement(d, version.next, signed.end, 3)
  const encap = algorithms && berElement(d, algorithms.next, signed.end, 3)
  if (!encap || encap.tag !== 0x30) return null
  const type = berElement(d, encap.start, encap.end, 4)
  const content = type && type.next < encap.end ? berElement(d, type.next, encap.end, 4) : null
  const octets = content && content.tag === 0xa0 ? berElement(d, content.start, content.end, 5) : null
  const out: Uint8Array[] = []
  if (!octets || !berOctets(d, octets, 5, out)) return null
  const all = new Uint8Array(out.reduce((n, b) => n + b.length, 0))
  let at = 0
  for (const b of out) {
    all.set(b, at)
    at += b.length
  }
  return all
}

/** text parts shown as text (a delivery report's details) */
const SHOWN_TEXT = /^(?:text\/plain|text\/rfc822-headers|message\/delivery-status|message\/disposition-notification|message\/feedback-report)$/

/** RFC 3676 format=flowed: lines ending in a space go on in the next (quoted lines with as many '>'), space-stuffing undone */
export function unflow(text: string, delsp: boolean): string {
  const out: string[] = []
  let soft = false
  let quote = -1
  for (const raw of text.split(/\r?\n/)) {
    const q = /^>*/.exec(raw)![0].length
    let line = raw.slice(q)
    if (line.startsWith(' ')) line = line.slice(1)
    const flowed = line.endsWith(' ') && line !== '-- '
    if (flowed && delsp) line = line.slice(0, -1)
    // ("-- " starts the signature: a line of its own also after a flowed one, RFC 3676, 4.3)
    if (soft && q === quote && line !== '-- ') out[out.length - 1] += line
    else out.push('>'.repeat(q) + (q && line ? ' ' : '') + line)
    soft = flowed
    quote = q
  }
  return out.join('\n')
}

/** RFC 1896 text/enriched as plain text: its formatting commands left out, "<<" a "<", a lone line break a space */
export function unenrich(text: string): string {
  // the parameters of commands first, by a scan: one expression would look for the end of every "<param>" that has
  // none to the end of the text (a time that grows with the square of its length)
  const open = /<param>/gi
  const close = /<\/param>/gi
  let kept = ''
  let at = 0
  for (let m = open.exec(text); m; m = open.exec(text)) {
    close.lastIndex = open.lastIndex
    const end = close.exec(text)
    // (one with no end: neither has any after it)
    if (!end) break
    kept += text.slice(at, m.index)
    at = open.lastIndex = close.lastIndex
  }
  kept += text.slice(at)
  return kept.replace(/<<|<\/?[A-Za-z0-9-]{1,60}>|(?:\r?\n)+/g, (m) => {
    if (m === '<<') return '<'
    if (m[0] === '<') return ''
    const breaks = m.split('\n').length - 1
    return breaks === 1 ? ' ' : '\n'.repeat(breaks - 1)
  })
}

function textOf(e: Entity, ct: { value: string; params: Record<string, string> }): string {
  const bytes = partBytes(e)
  let text = decodeCharset(bytes, ct.params.charset || (ct.value === 'text/html' ? metaCharset(bytes) : undefined))
  if (ct.value === 'text/plain' && ct.params.format?.toLowerCase() === 'flowed') text = unflow(text, ct.params.delsp?.toLowerCase() === 'yes')
  if (ct.value === 'text/enriched') text = unenrich(text)
  return text
}

const CALENDAR = /^(?:text\/calendar|application\/ics)$/

/** what a part says of itself: its type with the parameters, its file name, whether it is attached, not read with the text (RFC 2183), and whether nothing but the name says so */
function partOf(e: Entity) {
  const ct = parseParams(header(e, 'content-type') ?? 'text/plain')
  const disp = parseParams(header(e, 'content-disposition'))
  const name = disp.params.filename ?? ct.params.name ?? ''
  // (a type that is not one, "text" with no subtype: plain text as RFC 2045 says, or a file of unknown type when it has a name)
  const type = !ct.value ? 'text/plain' : ct.value.includes('/') ? ct.value : name ? 'application/octet-stream' : 'text/plain'
  return { ct, type, name, attached: disp.value === 'attachment' || (!!name && disp.value !== 'inline'), byName: !!name && !disp.value }
}

const isShown = (type: string) => type === 'text/html' || type === 'text/enriched' || SHOWN_TEXT.test(type)

/**
 * Whether a part of a `multipart/alternative` is no form of the text but a file ("separate from the main body of the
 * mail message", RFC 2183, 2.2): a program with one multipart for everything puts the invoice there, or the pictures
 * the HTML shows. A text without a name is a form of it also when it cannot be shown (`text/x-amp-html`); a Content-ID
 * makes no file of it, Exchange gives every part one.
 */
function isFile(e: Entity): boolean {
  const { type, name, attached } = partOf(e)
  if (type.startsWith('multipart/')) return false
  return attached || CALENDAR.test(type) || !(isShown(type) || (type.startsWith('text/') && !name))
}

/** the text a part is or has in it: 2, one that no name makes a file; 1, none but with a name, which can be files; 0, none */
function textIn(e: Entity, depth: number): number {
  const { ct, type, attached, byName } = partOf(e)
  if (!type.startsWith('multipart/')) return !isShown(type) ? 0 : !attached ? 2 : byName ? 1 : 0
  return depth < MAX_DEPTH ? partsOf(e, ct.params).reduce((most, p) => Math.max(most, textIn(p, depth + 1)), 0) : 0
}

/** a calendar file, by its type or name */
export const isCalendar = (type: string, name: string) => /^(?:text\/(?:x-v)?calendar|application\/ics)\b/i.test(type) || /\.ics$/i.test(name)

class Reader {
  readonly msg: MailMessage
  /** the files among the parts of a `multipart/alternative`, kept beside the form shown */
  private alternatives = new Set<MailAttachment>()

  constructor(top: Entity, private depth: number) {
    const date = header(top, 'date') ?? ''
    const parsed = parseDate(date)
    const importance = (header(top, 'importance') ?? header(top, 'x-priority') ?? '').trim().toLowerCase()
    this.msg = {
      subject: headerText(top, 'subject'),
      from: parseAddresses(header(top, 'from') ?? header(top, 'sender') ?? ''),
      to: parseAddresses(top.headers.filter((h) => h[0] === 'to').map((h) => h[1]).join(', ')),
      cc: parseAddresses(top.headers.filter((h) => h[0] === 'cc').map((h) => h[1]).join(', ')),
      bcc: parseAddresses(top.headers.filter((h) => h[0] === 'bcc').map((h) => h[1]).join(', ')),
      ...(parsed ? { date: parsed } : date ? { dateText: decodeWords(date) } : {}),
      ...(/^(?:high|urgent|[12]\b)/.test(importance) ? { importance: 'high' as const } : /^(?:low|non-urgent|[45]\b)/.test(importance) ? { importance: 'low' as const } : {}),
      body: [],
      attachments: [],
    }
    this.entity(top, 0)
    this.dropCopies()
  }

  /** a file kept from the alternatives that the message has a second time (the same bytes and the same name, a calendar under any) is listed once */
  private dropCopies() {
    if (!this.alternatives.size) return
    // (a picture the HTML shows by its Content-ID is not one that is only attached)
    const about = (a: MailAttachment) => JSON.stringify([a.data!.length, ...(isCalendar(a.type, a.name) ? [] : [a.name, a.cid, a.location])])
    const kept = new Set([...this.alternatives].map(about))
    const attached = new Map<string, MailAttachment>()
    for (const a of this.msg.attachments) if (!this.alternatives.has(a) && kept.has(about(a))) attached.set(about(a) + binary(a.data!), a)
    this.msg.attachments = this.msg.attachments.filter((a) => {
      if (!this.alternatives.has(a)) return true
      const key = about(a) + binary(a.data!)
      const same = attached.get(key)
      if (!same) return !!attached.set(key, a)
      // (the one that stays is the invitation then)
      if (a.invitation) same.invitation = true
      return false
    })
  }

  private get body(): MailBody[] {
    return this.msg.body
  }

  /**
   * Whether a part is read as the text of the message. The first text is it also when it has a name: with no disposition
   * the program decides (RFC 2183, 2), and Outlook takes the first one that is no "attachment" ([MS-OXCMAIL]
   * 2.2.3.3.2). A later one with a name is a file.
   */
  private isText({ type, attached, byName }: ReturnType<typeof partOf>): boolean {
    return isShown(type) && (!attached || (byName && !this.body.length))
  }

  /** a part: shown (body), or attached */
  private entity(e: Entity, depth: number): void {
    const part = partOf(e)
    const { ct, type, name } = part
    if (depth > MAX_DEPTH) return
    if (type === 'multipart/encrypted') this.msg.encrypted = true
    if (PKCS7.test(type)) {
      const kind = (ct.params['smime-type'] ?? '').toLowerCase()
      // signed only: the message is inside, as it is
      const inside = kind === 'signed-data' || !kind ? signedContent(partBytes(e)) : null
      if (inside) return this.entity(parseEntity(binary(inside)), depth + 1)
      if (kind !== 'signed-data' && kind !== 'certs-only') this.msg.encrypted = true
    }
    if (type.startsWith('multipart/')) return this.multipart(e, type, ct.params, depth)
    if (this.isText(part)) {
      if (type === 'text/html') this.body.push({ html: textOf(e, ct) })
      else this.body.push({ text: textOf(e, ct) })
      // (one with a name can be a file that was sent without a text, a table of figures or a log: it is listed too, to be saved)
      if (!part.attached) return
    }
    if (SIGNATURE.test(type)) return
    this.attach(e, type, name, depth)
  }

  private attach(e: Entity, type: string, name: string, depth: number): MailAttachment {
    const data = partBytes(e)
    const cid = header(e, 'content-id')?.trim().replace(/^<|>$/g, '')
    const location = header(e, 'content-location')?.trim()
    const charset = CALENDAR.test(type) ? parseParams(header(e, 'content-type')).params.charset : undefined
    const a: MailAttachment = { name: fileName(name), type, data, ...(cid ? { cid } : {}), ...(location ? { location } : {}), ...(charset ? { charset } : {}) }
    if (type === 'message/rfc822' || type === 'message/global') {
      const inner = parseEntity(type === 'message/global' ? decodeCharset(data, 'utf-8') : binary(data))
      if (depth < MAX_DEPTH && this.depth < MAX_DEPTH) a.message = new Reader(inner, this.depth + 1).msg
      if (!a.name) a.name = cleanName(a.message?.subject || 'message').replace(/[\\/:*?"<>|]+/g, '_') + '.eml'
    }
    // (an invitation's calendar mostly has no name: the one mail programs give it)
    if (!a.name) a.name = CALENDAR.test(type) ? 'invite.ics' : defaultName(type, this.msg.attachments.length + 1)
    this.msg.attachments.push(a)
    return a
  }

  private multipart(e: Entity, type: string, params: Record<string, string>, depth: number): void {
    const parts = partsOf(e, params)
    if (!parts.length) return
    if (type === 'multipart/alternative') {
      // the richest form that can be shown: the last one (RFC 2046) among HTML, related HTML, plain text
      const score = (p: Entity) => {
        const t = partOf(p).type
        // (a text with a name after one without, also where it stands among the files of a form that holds nothing else)
        return (t === 'text/html' ? 3 : t === 'multipart/related' || t === 'multipart/mixed' ? 2 : t === 'text/plain' ? 1 : isShown(t) || t.startsWith('multipart/') ? 0 : -1) - (textIn(p, depth + 1) === 1 ? 9 : 0)
      }
      const forms = parts
        // (the message itself can be in an S/MIME part, or every form of it has a name: read when there is no other form)
        .filter((p) => !isFile(p) || PKCS7.test(partOf(p).type) || this.isText(partOf(p)))
        .map((part) => ({ part, score: score(part) }))
        .sort((a, b) => a.score - b.score)
      const rest = new Set(parts)
      const had = this.body.length
      // (one that holds nothing but files leaves the text to the next)
      while (forms.length && this.body.length === had) {
        const best = forms.pop()!.part
        rest.delete(best)
        this.entity(best, depth + 1)
      }
      for (const p of rest) {
        const before = this.msg.attachments.length
        this.files(p, depth + 1)
        // (the calendar of an invitation is not another form of the text: it says when, and is the file a calendar takes)
        if (CALENDAR.test(partOf(p).type)) for (const a of this.msg.attachments.slice(before)) a.invitation = true
      }
      return
    }
    if (type === 'multipart/related') {
      // the root (named by `start`, else the first part) is shown, the others are what it shows
      // (else the first of the type the message says, else the first that can be shown: some programs put the pictures first)
      const start = params.start?.replace(/^<|>$/g, '')
      const typeOf = (p: Entity) => parseParams(header(p, 'content-type') ?? 'text/plain').value || 'text/plain'
      const root =
        (start && parts.find((p) => header(p, 'content-id')?.trim().replace(/^<|>$/g, '') === start)) ||
        (params.type && parts.find((p) => typeOf(p) === params.type.toLowerCase())) ||
        parts.find((p) => /^(?:text|multipart)\//.test(typeOf(p))) ||
        parts[0]
      this.entity(root, depth + 1)
      for (const p of parts) if (p !== root) this.related(p, depth + 1)
      return
    }
    if (type === 'multipart/signed') return this.entity(parts[0], depth + 1)
    // mixed, digest, report…: the parts in order; the first shown one is the body, more text goes on after it
    for (const p of parts) this.entity(p, depth + 1)
  }

  /** a part of a `multipart/alternative` other than the form shown: a file is attached, another form of the text is left out, but for the files in it */
  private files(e: Entity, depth: number): void {
    const { ct, type, name } = partOf(e)
    if (depth > MAX_DEPTH || SIGNATURE.test(type)) return
    if (type.startsWith('multipart/')) for (const p of partsOf(e, ct.params)) this.files(p, depth + 1)
    else if (isFile(e)) this.alternatives.add(this.attach(e, type, name, depth))
  }

  /** a resource of an HTML body (a picture): attached, the body shows it by its Content-ID or location */
  private related(e: Entity, depth: number): void {
    const ct = parseParams(header(e, 'content-type') ?? 'application/octet-stream')
    if (ct.value.startsWith('multipart/')) return this.multipart(e, ct.value, ct.params, depth)
    const disp = parseParams(header(e, 'content-disposition'))
    this.attach(e, ct.value || 'application/octet-stream', disp.params.filename ?? ct.params.name ?? '', depth)
  }
}

const EXT: Record<string, string> = { 'image/png': 'png', 'image/jpeg': 'jpg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/webp': 'webp', 'text/calendar': 'ics', 'text/vcard': 'vcf', 'text/x-vcard': 'vcf', 'application/pdf': 'pdf' }

/** a file name for an attachment that has none */
function defaultName(type: string, n: number): string {
  return `attachment-${n}.${EXT[type] ?? (type.startsWith('text/') ? 'txt' : 'bin')}`
}

/** Reads an Internet message (the bytes of a .eml file). */
export function readEml(bytes: Uint8Array): MailMessage {
  return new Reader(parseEntity(binary(bytes)), 0).msg
}

/** An Apple Mail .emlx file: its first line is the message's length in bytes, an XML property list follows the message. */
export function readEmlx(bytes: Uint8Array): MailMessage {
  const head = binary(bytes.subarray(0, 32))
  const m = /^\s*(\d+)[ \t]*\r?\n/.exec(head)
  if (!m) return readEml(bytes)
  const start = m[0].length
  return readEml(bytes.subarray(start, Math.min(bytes.length, start + Number(m[1]))))
}

/** the start of an Internet message: header lines, among them those every message has */
export function looksLikeEml(head: Uint8Array): boolean {
  const text = binary(head.subarray(0, 4096))
  const lines = /^(?:[!-9;-~]+:[^\r\n]*\r?\n(?:[ \t][^\r\n]*\r?\n)*)+/.exec(text.replace(/^(?:From [^\r\n]*\r?\n)/, ''))
  if (!lines) return false
  const names = new Set([...lines[0].matchAll(/^([!-9;-~]+):/gm)].map((x) => x[1].toLowerCase()))
  // a web page saved by a browser (MHTML) has From / Subject / Date too, but neither recipients nor relays
  if (names.has('snapshot-content-location') || /^From: ["<]Saved by /im.test(lines[0])) return false
  return (names.has('from') || names.has('received') || names.has('return-path')) && (names.has('to') || names.has('received') || names.has('message-id') || names.has('subject'))
}
