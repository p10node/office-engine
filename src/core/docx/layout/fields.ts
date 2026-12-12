/** Date and time fields as Word shows them: the picture of a `\@` switch ("dd.MM.yyyy", "MMMM d, yyyy", "h:mm am/pm"). */

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

/**
 * The text of a DATE or TIME field at `now`, by the picture of its `\@` switch (Word's default pictures without one:
 * M/d/yyyy, h:mm AM/PM). Month and day names in English. Undefined for an instruction that is neither.
 */
export function formatDate(now: Date, instr: string): string | undefined {
  const kind = /^\s*(DATE|TIME)\b/i.exec(instr)?.[1].toUpperCase()
  if (!kind) return undefined
  const pic = /\\@\s*(?:"([^"]*)"|(\S+))/.exec(instr)
  const picture = pic ? (pic[1] ?? pic[2]) : kind === 'DATE' ? 'M/d/yyyy' : 'h:mm AM/PM'
  return formatPicture(now, picture)
}

export function formatPicture(d: Date, picture: string): string {
  const pad = (n: number, w = 2) => String(n).padStart(w, '0')
  const h24 = d.getHours()
  const h12 = h24 % 12 || 12
  const ampm = /am\/pm|AM\/PM|a\/p|A\/P/.exec(picture)?.[0]
  let out = ''
  for (let i = 0; i < picture.length && out.length < 500; ) {
    const rest = picture.slice(i)
    if (rest[0] === "'") {
      const end = picture.indexOf("'", i + 1)
      out += picture.slice(i + 1, end < 0 ? picture.length : end)
      i = end < 0 ? picture.length : end + 1
      continue
    }
    const run = /^(d+|M+|y+|h+|H+|m+|s+)/.exec(rest)?.[0]
    if (run) {
      const n = run.length
      switch (run[0]) {
        case 'd': out += n >= 4 ? DAYS[d.getDay()] : n === 3 ? DAYS[d.getDay()].slice(0, 3) : n === 2 ? pad(d.getDate()) : String(d.getDate()); break
        case 'M': out += n >= 4 ? MONTHS[d.getMonth()] : n === 3 ? MONTHS[d.getMonth()].slice(0, 3) : n === 2 ? pad(d.getMonth() + 1) : String(d.getMonth() + 1); break
        case 'y': out += n <= 2 ? pad(d.getFullYear() % 100) : String(d.getFullYear()); break
        case 'h': out += n >= 2 ? pad(ampm ? h12 : h24) : String(ampm ? h12 : h24); break
        case 'H': out += n >= 2 ? pad(h24) : String(h24); break
        case 'm': out += n >= 2 ? pad(d.getMinutes()) : String(d.getMinutes()); break
        case 's': out += n >= 2 ? pad(d.getSeconds()) : String(d.getSeconds()); break
      }
      i += n
      continue
    }
    if (ampm && rest.startsWith(ampm)) {
      const pm = h24 >= 12
      out += ampm === 'am/pm' ? (pm ? 'pm' : 'am') : ampm === 'AM/PM' ? (pm ? 'PM' : 'AM') : ampm === 'a/p' ? (pm ? 'p' : 'a') : pm ? 'P' : 'A'
      i += ampm.length
      continue
    }
    out += rest[0]
    i++
  }
  return out
}
