/** How much of a file the reader can hold, and how a file past that is refused. */

const MIB = 1024 * 1024

/**
 * The characters one string holds: 2^29 − 24 in V8 (Chromium, Node), 2^30 − 2 in Firefox, 2^31 − 1 in JavaScriptCore
 * (Safari, Bun). Asked of the runtime: joining a string to itself copies nothing.
 */
export const MAX_STRING = /* @__PURE__ */ (() => {
  let s = 'x'
  try {
    while (s.length < 2 ** 30) s += s
  } catch {
    return s.length < 2 ** 29 ? 2 ** 29 - 24 : 2 ** 30 - 2
  }
  return 2 ** 31 - 1
})()

/**
 * Bytes that may still be one string: a character takes three at most in UTF-8 (one of four counts for two). A buffer
 * of 2 GB or more is not decoded by any runtime.
 */
export const TEXT_BYTES = Math.min(3 * MAX_STRING, 2 ** 31 - 1)

/**
 * What a package may ask of the reader. The sizes in a ZIP are whatever its author wrote: a file of a few kilobytes
 * can announce (or unpack to) gigabytes, and name the same part twice. Past these limits the file is refused with
 * an error instead of the memory being asked for. They are far above what documents hold (an object, so that the
 * tests can lower them).
 */
export const ZIP_LIMITS = {
  /** entries of the central directory */
  entries: 200_000,
  /** bytes of the central directory */
  directory: 256 * MIB,
  /** bytes of a part read whole into memory (`bytes`, `text`): XML parsed as one text, pictures */
  whole: 1024 * MIB,
  /** bytes of a part read as a stream (`stream`): sheet data, whose cells are kept and not their source */
  stream: 16 * 1024 * MIB,
  /** bytes of a document's body: past this no text is short enough for `string`, whatever its letters */
  body: TEXT_BYTES,
  /**
   * characters kept as one string: a part read as one text, a cell, a document's body. (That one is streamed, but its
   * source is kept and a save writes it as one: a longer one would open and take edits that could not be saved.)
   */
  string: MAX_STRING,
  /** characters between two tags where they are kept (a run's text, a cell's, the space between paragraphs): the shortest of the longest strings, no text is near it */
  run: 2 ** 29 - 24,
}

/**
 * A web page saved as one file (MHTML) names a picture as often as it likes, and an HTML file has to hold it each time:
 * the characters that pictures may take where they are used again. Past it they stand once, and a message says so.
 */
export const PAGE_LIMITS = { again: 32 * MIB }
/** What is read of the files embedded whole in a document (`w:altChunk`; an object, so that the tests can lower it). */
export const CHUNK_LIMITS = {
  /** bytes of all of them, unpacked, each counted as often as it is shown */
  bytes: 128 * MIB,
}

/** What is read of the shapes a .ppt holds a second time, each as a small package (an object, so that the tests can lower it). */
export const SHAPE_LIMITS = {
  /** bytes of all of them, unpacked: their XML (a shape has a few thousand), and their pictures; the shapes past it stay the pictures the file has for them */
  xml: 16 * MIB,
  pictures: 128 * MIB,
  /** bytes of one shape that is read for its preset alone: its geometry stands near the beginning */
  head: 16 * 1024,
}

/** What is read of the calendar files of a mail message into its header (the files themselves are saved whole). */
export const CALENDAR_LIMITS = {
  /** bytes of a calendar that is read */
  bytes: 16 * MIB,
  /** events shown in a message's header; the number of the others is said */
  events: 5,
  /** characters of a title, a place, a name */
  text: 1000,
}

/** a file refused for its size: the message is for the user */
export class LimitError extends Error {}

export const tooLarge = (what: string, limit: number, of = 'unpacked') => new LimitError(`${what} is too large to open (over ${Math.round(limit / MIB)} MB ${of})`)

/** `a` and `b` as one string, refused past `limit` characters: the runtime's own error says nothing a user can read */
export function joined(a: string, b: string, what: string, limit: number): string {
  if (a.length + b.length > limit) throw tooLarge(what, limit)
  return a + b
}

/** the length of UTF-8 bytes as a string */
function utf8Length(b: Uint8Array): number {
  let n = 0
  for (let i = 0; i < b.length; i++) n += b[i] >= 0xf0 ? 2 : (b[i] & 0xc0) !== 0x80 ? 1 : 0
  return n
}

/**
 * `b` decoded whole, refused when it is longer than a string gets. By its characters, not its bytes: 900 MB of Chinese
 * are 300 million characters, and open. (What a runtime does past its longest string: Chromium gives an empty text, so
 * a file of 600 MB opened as an empty document; Node fails with an error of its own.)
 */
export function decodeWhole(dec: TextDecoder, b: Uint8Array, what: string, of?: string): string {
  const limit = ZIP_LIMITS.string
  if (b.length <= limit) return dec.decode(b)
  let text = ''
  if (dec.encoding !== 'utf-8' || utf8Length(b) <= limit) {
    try {
      text = dec.decode(b)
    } catch {
      // (longer than a string gets: refused below, as an empty text is)
    }
  }
  if (!text || text.length > limit) throw tooLarge(what, limit, of)
  return text
}

/** a file refused because the runtime has no room for it (`cause`: what it said) */
export const noRoom = (cause?: unknown, to: 'open' | 'save' = 'open') => new LimitError(`The file is too large to ${to}: it needs more memory than there is`, { cause })

/**
 * How the runtimes say that a string or a buffer is too long, or that no memory is left: the whole message, since a
 * message may quote a file's name, an address or a host's own words.
 */
const NO_ROOM = /^(?:invalid string length|cannot create a string longer than 0x[\da-f]+ characters|allocation size overflow|out of memory|(?:array ?buffer|memory) allocation failed|invalid (?:array buffer|typed array) length(?:: -?\d+)?)\.?$/i

/** `e`, in words a user can read when it is the runtime running out of room; any other error as it is */
export const readable = (e: unknown, to?: 'open' | 'save'): Error => {
  const err = e instanceof Error ? e : new Error(String(e))
  return !(err instanceof LimitError) && NO_ROOM.test(err.message) ? noRoom(err, to) : err
}
