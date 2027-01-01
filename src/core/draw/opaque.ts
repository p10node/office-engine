/**
 * Whether the picture of these bytes has no clear pixels: a JPEG, a PNG of no alpha channel and no transparent color. The
 * first bytes of a picture are enough, as a PNG says so before its pixels.
 */
export function opaque(b: Uint8Array): boolean {
  if (b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return true
  if (b.length < 33 || b[0] !== 0x89 || b[1] !== 0x50 || b[2] !== 0x4e || b[3] !== 0x47) return false
  const type = b[25]
  if (type === 4 || type === 6) return false
  // a transparent color (tRNS) before the pixels
  for (let at = 8; at + 8 <= b.length; ) {
    const len = ((b[at] << 24) | (b[at + 1] << 16) | (b[at + 2] << 8) | b[at + 3]) >>> 0
    const name = String.fromCharCode(b[at + 4], b[at + 5], b[at + 6], b[at + 7])
    if (name === 'tRNS') return false
    if (name === 'IDAT' || name === 'IEND') return true
    at += 12 + len
  }
  return false
}
