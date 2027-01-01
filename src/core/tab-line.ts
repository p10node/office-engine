/** A tab at the end of a line, for the slide on screen and in the PDF alike */

/** px a tab's stop may be past the end of its line and still be at it */
export const TAB_SLACK = 0.5

/** whether the first line of `text`, which stands after a tab, has more than spaces, tabs and marks that are not seen */
export const hasInk = (text: string) => /[^ \t\u3000\u200b-\u200f\ufeff]/.test(text.split(/[\n\r\v]/, 1)[0])
