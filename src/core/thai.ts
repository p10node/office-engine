/** Numbers in Thai words, as Excel's BAHTTEXT and Word's Thai numbering write them. */

export const THAI_DIGITS = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า']
const THAI_PLACES = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน']

/** a whole number below a million in Thai words; `after`: there are millions before it */
export function thaiGroup(n: number, after = false): string {
  let out = ''
  const digits = String(n)
  for (let i = 0; i < digits.length; i++) {
    const d = Number(digits[i])
    const place = digits.length - 1 - i
    if (d === 0) continue
    if (place === 1 && d === 1) out += THAI_PLACES[1]
    else if (place === 1 && d === 2) out += 'ยี่' + THAI_PLACES[1]
    // a final one after anything else is "et"
    else if (place === 0 && d === 1 && (after || digits.length > 1)) out += 'เอ็ด'
    else out += THAI_DIGITS[d] + THAI_PLACES[place]
  }
  return out
}

/** a whole number in Thai words (nothing for 0) */
export function thaiNumber(n: number): string {
  if (n === 0) return ''
  const high = Math.floor(n / 1e6)
  return (high ? thaiNumber(high) + 'ล้าน' : '') + thaiGroup(n % 1e6, high > 0)
}
