/** Which pictures and shapes in the lines of text are alone on their line: known once the text is laid out. */

/** what is text beside a picture (see `objectRooms`) */
const INK = /[^ \t\n\u200b]/

/**
 * whether `b`, which comes before `a` in the text (`back`) or after it, is on the same line: beside it, and not above or
 * below (the letters of close lines reach into each other, their middles do not); `under`: the room below `a`
 */
const inLine = (a: DOMRect, b: DOMRect, back: boolean, under: number) =>
  (b.right <= a.left + 1 || b.left >= a.right - 1) && (back ? b.bottom > a.top + 0.5 : (b.top + b.bottom) / 2 < a.bottom + under)

/** Whether there is text on the line of an object, next to it or to others beside it. `under`: the room it has below it (px). */
function textBeside(el: HTMLElement, back: boolean, under: number): boolean {
  let at = el
  while (at.parentElement && !at.parentElement.classList.contains('de-p')) at = at.parentElement
  let from = el.getBoundingClientRect()
  for (let n = back ? at.previousSibling : at.nextSibling; n; n = back ? n.previousSibling : n.nextSibling) {
    const drawn = n instanceof Element && (n.matches('[data-drawn]') ? n : n.querySelector('[data-drawn]'))
    if (drawn) {
      // (one that floats takes no place in the line)
      if (drawn.matches('.de-float, .de-float-of')) continue
      const to = drawn.getBoundingClientRect()
      if (!inLine(from, to, back, under)) return false
      from = to
      continue
    }
    // (nor is the number of a list text beside it)
    if (n instanceof Element && !n.matches('[data-o], a, button')) continue
    const texts: Text[] = []
    const walk = document.createTreeWalker(n, NodeFilter.SHOW_TEXT)
    for (let t = n instanceof Text ? n : walk.nextNode(); t; t = walk.nextNode()) texts.push(t as Text)
    for (const t of back ? texts.reverse() : texts)
      for (let k = 0; k < t.data.length; k++) {
        const i = back ? t.data.length - 1 - k : k
        if (!INK.test(t.data[i])) continue
        const range = document.createRange()
        range.setStart(t, i)
        range.setEnd(t, i + 1)
        return inLine(from, range.getBoundingClientRect(), back, under)
      }
  }
  return false
}

/**
 * Marks the objects under `root` that no text is beside, as the text wraps before and after them: each has the room of
 * one alone (`data-lone`, see `objectRooms`), as in Word and the PDF.
 */
export function layoutRooms(root: ParentNode) {
  const alone = new Map<HTMLElement, boolean>()
  for (const el of root.querySelectorAll<HTMLElement>('[data-lone], [data-on-own]')) {
    const { width } = el.getBoundingClientRect()
    const has = el.dataset.lone !== undefined && !!width
    const under = has && el.hasAttribute('data-on-own') ? Number(el.dataset.lone) * (4 / 3) * (width / (el.offsetWidth || width)) : 0
    alone.set(el, has && !textBeside(el, true, under) && !textBeside(el, false, under))
  }
  for (const [el, yes] of alone) if (yes !== el.hasAttribute('data-on-own')) el.toggleAttribute('data-on-own', yes)
}
