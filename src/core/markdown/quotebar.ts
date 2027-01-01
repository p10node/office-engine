/**
 * The bar at the left of a quote. A paragraph has a bar and a bullet for `> - text` and for `- > text`: the shade of the
 * bar, which nobody sees, says how many of the quotes around it begin in the item.
 */

/** the most quotes that can begin in an item for its first paragraph to have its marker */
export const MAX_WITHIN = 12

export const quoteColor = (within = 0): string => `BFBFB${(15 - within).toString(16).toUpperCase()}`

/** the number `quoteColor` was given; 0 for a color of any other kind */
export const quotesWithin = (color: string | undefined): number => {
  const m = /^#?bfbfb([3-9a-f])$/i.exec(color ?? '')
  return m ? 15 - parseInt(m[1], 16) : 0
}
