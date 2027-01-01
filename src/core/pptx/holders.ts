/**
 * Which placeholder of another layout each shape of a slide takes, and what that does to a picture in one.
 */

export interface Placeholder {
  type?: string
  idx?: string
}

/** what a shape in a placeholder holds: a picture and a table or chart go into no place for text alone */
export type Holds = 'text' | 'picture' | 'object'

/** the number of a placeholder that has none in the slide's layout, as PowerPoint writes it */
export const NO_PLACE = '4294967295'

const OBJECTS = ['chart', 'tbl', 'dgm', 'media', 'clipArt']

/** which placeholders may stand for one another: the two titles; text and content of any kind, a subtitle among them */
const phClass = (p: Placeholder) => (p.type === 'title' || p.type === 'ctrTitle' ? 'title' : !p.type || ['body', 'obj', 'subTitle'].includes(p.type) ? 'body' : p.type)
/** a place for content of any kind (not one for text, as `body` and `subTitle` are) */
const isContent = (p: Placeholder) => !p.type || p.type === 'obj'
const sameIdx = (a: Placeholder, b: Placeholder) => (a.idx ?? '0') === (b.idx ?? '0')

/** whether what a shape holds can be in the place `to` */
const fits = (holds: Holds, to: Placeholder) => holds === 'text' || (phClass(to) !== 'title' && to.type !== 'body' && to.type !== 'subTitle')

export interface Held {
  ph: Placeholder
  holds: Holds
  /** nothing in it */
  empty?: boolean
  /** where it says it is itself (EMU) */
  box?: Frame
  /** of a picture, table or chart: whether that is where it would be put in the place `to` */
  sits?: (to: Placeholder, box: Frame) => boolean
}
export interface Frame {
  x: number
  y: number
  w: number
  h: number
}
/** (a place written from the px of a slide is not that of the layout to the last EMU) */
export const sameFrame = (a: Frame | undefined, b: Frame | undefined) => !!a && !!b && (['x', 'y', 'w', 'h'] as const).every((k) => Math.abs(a[k] - b[k]) < 9525)
/** whether the middle of `a` is in `b` */
const middleIn = (a: Frame | undefined, b: Frame | undefined) => !!a && !!b && Math.abs(a.x + a.w / 2 - b.x - b.w / 2) < b.w / 2 && Math.abs(a.y + a.h / 2 - b.y - b.h / 2) < b.h / 2

/**
 * For each of `shapes` the one of `places` it takes, or none, as PowerPoint gives them: a picture a picture place before
 * all; then content a place for content and text one for text, the first the first, the second the second, whatever
 * their order on the slide, so that each column stays where it is; then a picture, table or chart any place for content;
 * and only what is left over a place of the other kind. `were`: the places of the layout the shapes are in, which say
 * the first from the second (a number says it not: the left column has 1 in one layout and 2 in another). Each place is
 * taken once: by what is in a place of the layout before what is in none of them any more (`NO_PLACE`; that says where it
 * is itself), and by an empty shape last. Before all of that a shape that says it is just where a place is (a picture,
 * table or chart: where it is put in one, `sits`) takes that one: it got its frame from there when a layout between had no place for it, and any other shape would lie on it.
 */
export function matchHolders<F extends Placeholder & { box?: Frame }>(shapes: Held[], places: F[], were?: Placeholder[]): (F | undefined)[] {
  const free = [...places]
  const out: (F | undefined)[] = shapes.map(() => undefined)
  const take = (k: number, to: F | undefined) => {
    if (!to) return
    out[k] = to
    free.splice(free.indexOf(to), 1)
  }
  const before = (were ?? shapes.map((s) => s.ph)).filter((p) => p.idx !== NO_PLACE)
  const rank = (s: Held) => (before.findIndex((p) => phClass(p) === phClass(s.ph) && sameIdx(p, s.ph)) + 1 || before.length + 1)
  const order = shapes.map((_, k) => k).sort((a, b) => rank(shapes[a]) - rank(shapes[b]) || a - b)
  shapes.forEach((s, k) => {
    if (s.box && !s.empty) take(k, free.find((to) => phClass(to) === phClass(s.ph) && fits(s.holds, to) && (s.sits && to.box ? s.sits(to, to.box) : sameFrame(s.box, to.box))))
  })
  const turn = (s: Held) => (s.empty ? 2 : s.ph.idx === NO_PLACE ? 1 : 0)
  for (const now of [0, 1, 2]) {
    // (left over from a layout before, and about where a place is still free: another shape put there would lie on it)
    if (now === 1) order.forEach((k) => turn(shapes[k]) === 1 && !out[k] && take(k, free.find((to) => phClass(to) === phClass(shapes[k].ph) && isContent(to) === isContent(shapes[k].ph) && fits(shapes[k].holds, to) && middleIn(shapes[k].box, to.box))))
    const match = (rule: (ph: Placeholder, holds: Holds, to: F) => boolean) =>
      order.forEach((k) => {
        const s = shapes[k]
        if (!out[k] && turn(s) === now) take(k, free.find((to) => fits(s.holds, to) && rule(s.ph, s.holds, to)))
      })
    match((ph, holds, to) => holds === 'picture' && to.type === 'pic' && sameIdx(ph, to))
    match((_, holds, to) => holds === 'picture' && to.type === 'pic')
    // (a title, and a place for one kind of thing alone, as a chart's: by class and number)
    match((ph, _, to) => phClass(ph) !== 'body' && phClass(ph) === phClass(to) && sameIdx(ph, to))
    match((ph, _, to) => phClass(ph) !== 'body' && phClass(ph) === phClass(to))
    for (const content of [true, false]) {
      const kind = (p: Placeholder) => phClass(p) === 'body' && isContent(p) === content
      const [from, to] = [before.filter(kind), places.filter(kind)]
      shapes.forEach((s, k) => {
        const same = !out[k] && turn(s) === now && kind(s.ph) ? to[from.findIndex((p) => sameIdx(p, s.ph))] : undefined
        if (same && free.includes(same) && fits(s.holds, same)) take(k, same)
      })
      // (more shapes than places, or the first of them gone)
      match((ph, _, to) => kind(ph) && kind(to))
    }
    match((ph, holds, to) => (holds !== 'text' || OBJECTS.includes(ph.type ?? '')) && isContent(to))
    match((ph, _, to) => phClass(ph) === phClass(to))
  }
  return out
}

/** the sides `a:srcRect` cuts off a picture, as fractions */
export type Crop = [l: number, t: number, r: number, b: number]

/**
 * The crop of a picture whose frame was `from` (with the crop `crop`) and is now `to`, so that it is not squeezed;
 * `picture`: the width of the whole picture over its height. A crop that only fills the frame (equal at both ends of
 * one direction, none in the other) is worked out anew from the whole picture: back in the frame of before it is the
 * one of before. Any other was chosen by hand, and nothing it cut off comes back: more is cut off what it left.
 */
export function cropFor(crop: Crop, picture: number, to: number): Crop {
  const [l, t, r, b] = crop
  const near = (x: number, y: number) => Math.abs(x - y) < 1e-4
  const fill = (near(l, r) && near(t, 0) && near(b, 0)) || (near(t, b) && near(l, 0) && near(r, 0))
  const [left, top, right, bottom] = fill ? [0, 0, 0, 0] : crop
  const [w, h] = [1 - left - right, 1 - top - bottom]
  if (!(w > 0 && h > 0 && picture > 0 && to > 0)) return crop
  // (the shape of what is shown now, against that of the new frame)
  const shown = (picture * w) / h
  const [x, y] = shown > to ? [(w * (1 - to / shown)) / 2, 0] : [0, (h * (1 - shown / to)) / 2]
  return [left + x, top + y, right + x, bottom + y]
}
