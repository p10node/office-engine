/**
 * What belongs to a shape, and what a save leaves out once the shape is deleted.
 *
 * Deleting takes the element out of the shape tree and nothing else, so that undo (the view's own, and a
 * collaborator's, which puts the element's XML back) finds everything where it was. What is noted then
 * (`noteDeleted`) is what belonged to the element: the shape ids in it, which animations, build entries and
 * connectors point at, and the relationships it named, through which it holds charts, documents and media. A save
 * (`dropDeleted`, on the copy of the package it writes) removes what of that nothing on the slide names any more,
 * and the parts that nothing in the package then leads to. Nothing is decided by looks: what was never noted
 * (a relationship a file came with and does not use) stays.
 */
import { dirOf, madeId, type OpcPackage, type Rels } from '../opc'
import type { Gone } from './comments'
import { escAttr, escText, getAttr, isNode, kidOf, kidsOf, local, parseRaw, removeKids, rootEl, serialize, setAttr, type RNode, takenBranch } from '../raw'
import { parseXml, SLIDE_UNDERSTOOD } from '../xml'

/**
 * By slide part, what was deleted from it: `#<shape id>`, `@<relationship id> <its target>`, and `vml <spid>` (the
 * shape an object had in the slide's legacy drawing). It only grows while a document is edited: whether a thing noted
 * is dropped is asked of the slide as it is saved, so what undo brought back is kept.
 */
export type Deleted = Map<string, Set<string>>

/** the entry of `Deleted` that is of no slide: one note for each slide deleted (and not brought back) */
const SLIDES = ''

/** notes that a slide was deleted; returns the note, for undo to take out and redo to put back */
export function noteSlideDeleted(deleted: Deleted): string {
  let noted = deleted.get(SLIDES)
  if (!noted) deleted.set(SLIDES, (noted = new Set()))
  const note = `slide ${noted.size}`
  noted.add(note)
  return note
}

export function restoreSlideNote(deleted: Deleted, note: string, there: boolean) {
  deleted.get(SLIDES)?.[there ? 'add' : 'delete'](note)
}

/**
 * The prefixes of the relationships' namespace in `xml`: those it declares, and `r` (a part written anew may leave it
 * to be declared when it is saved)
 */
export const relPrefixes = (xml: string) =>
  new Set(['r', ...[...xml.matchAll(/xmlns:([\w.-]+)\s*=\s*["']http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument)\/relationships["']/g)].map((m) => m[1])])

/** the relationship ids the part `xml` names: the attributes of the relationships' namespace (`r:id`, `r:embed`…), and VML's `o:relid` */
export function namedIn(xml: string): Set<string> {
  const prefixes = [...relPrefixes(xml)].map((p) => p.replace(/\./g, '\\.')).join('|')
  return new Set([...xml.matchAll(new RegExp(`\\s(?:(?:${prefixes}):[\\w.-]+|o:relid)\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, 'g'))].map((m) => m[1] ?? m[2]))
}

/**
 * The relationships of links put in here that `slide` does not name: of a link taken off or undone, or put in by an
 * edit that was rolled back and is nothing now (its shape was deleted by someone else). Which of them a copy of a room
 * has hangs on what it went through, so they are no part of the slide: not saved, and not compared.
 */
export async function idleLinks(pkg: OpcPackage, slide: string): Promise<Set<string>> {
  // (few slides have one: the slide, which may be large, is read only then)
  const made = [...(await pkg.rels(slide)).values()].filter((r) => r.external && r.type.endsWith('/hyperlink') && madeId(r.id))
  if (!made.length) return new Set()
  const named = namedIn(await pkg.text(slide))
  return new Set(made.filter((r) => !named.has(r.id)).map((r) => r.id))
}

/**
 * The relationships of `slide` to parts that are not there, which it does not name: of a link pasted to a slide that an
 * Undo then took away again (kept for its Redo). PowerPoint does not open a file with one.
 */
export async function lostRels(pkg: OpcPackage, slide: string): Promise<string[]> {
  const lost = [...(await pkg.rels(slide)).values()].filter((r) => !r.external && !pkg.has(r.target))
  if (!lost.length) return []
  const named = namedIn(await pkg.text(slide))
  return lost.filter((r) => !named.has(r.id)).map((r) => r.id)
}

/**
 * Takes out of `n` (paragraphs, or a shape) the links whose relationship `rels` has not: built on a template kept from
 * before their slide was deleted, they would name nothing. (A link that says no id, as an action button's to the next
 * slide, stays.)
 */
export function dropDeadLinks(n: RNode, rels: Rels) {
  const had = n.c.length
  n.c = n.c.filter((c) => {
    if (!isNode(c) || !/^hlink(Click|MouseOver|Hover)$/.test(local(c.q))) return true
    const id = getAttr(c, 'id', true)
    return !id || rels.has(id)
  })
  if (had && !n.c.length) n.self = true
  for (const c of n.c) if (isNode(c)) dropDeadLinks(c, rels)
}

/** the relationship ids `n` and what is below it name (attributes in the relationships' namespace) */
export function relIdsIn(n: RNode, prefixes: Set<string>, out = new Set<string>()): Set<string> {
  for (const m of n.a.matchAll(/([\w.-]+):([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) if (prefixes.has(m[1])) out.add(m[3] ?? m[4] ?? '')
  for (const c of n.c) if (isNode(c)) relIdsIn(c, prefixes, out)
  return out
}

/** `n` and every element below it, both branches of an `mc:AlternateContent` with them */
export function each(n: RNode, f: (x: RNode) => void) {
  f(n)
  for (const c of n.c) if (isNode(c)) each(c, f)
}

/**
 * Takes the `mc:Fallback` out of every `mc:AlternateContent` that holds `shape` below `n`; returns what was taken. (Of
 * one inside the shape, an equation of its text, nothing is taken.)
 */
export function takeFallbacks(n: RNode, shape: RNode): RNode[] {
  const out: RNode[] = []
  const holds = (x: RNode): boolean => {
    if (x === shape) return true
    let found = false
    for (const c of x.c) if (isNode(c) && local(c.q) !== 'Fallback' && holds(c)) found = true
    // (not where the Fallback is what is shown here: the Choice is not read, and the edit was made to the Fallback's)
    if (found && local(x.q) === 'AlternateContent' && local(takenBranch(x, SLIDE_UNDERSTOOD)?.q ?? '') !== 'Fallback') {
      out.push(...kidsOf(x, 'Fallback'))
      removeKids(x, 'Fallback')
    }
    return found
  }
  holds(n)
  return out
}

/** the shape of the slide's legacy drawing an embedded object or a control names (undefined for any other element) */
const vmlShapeOf = (n: RNode) => (/^(oleObj|control)$/.test(local(n.q)) ? getAttr(n, 'spid') : undefined)

/** notes in `into` what belongs to `shape`, which is being taken out of its slide */
export function noteDeleted(shape: RNode, prefixes: Set<string>, rels: Rels, into: Set<string>) {
  each(shape, (n) => {
    const id = local(n.q) === 'cNvPr' ? getAttr(n, 'id') : undefined
    if (id !== undefined) into.add(`#${Number(id)}`)
    const spid = vmlShapeOf(n)
    if (spid !== undefined) into.add(`vml ${spid}`)
  })
  for (const rid of relIdsIn(shape, prefixes)) {
    const r = rels.get(rid)
    if (r) into.add(`@${rid} ${r.target}`)
  }
}

/** the shape ids noted as deleted from a slide */
export const deletedIds = (noted: Set<string> | undefined): number[] => [...(noted ?? [])].filter((k) => k.startsWith('#')).map((k) => Number(k.slice(1)))

// ---------------------------------------------------------------- what points at a shape

/** the children of `n` of that name, those in an `mc:AlternateContent` among them (its first choice) */
function listed(n: RNode | undefined, name: string, out: RNode[] = []): RNode[] {
  for (const c of n?.c ?? []) {
    if (!isNode(c)) continue
    if (local(c.q) === name) out.push(c)
    else if (local(c.q) === 'AlternateContent') listed(kidOf(c, 'Choice'), name, out)
  }
  return out
}

const parsIn = (par: RNode) => listed(kidOf(kidOf(par, 'cTn'), 'childTnLst'), 'par')
const EFFECT_START = /^(clickEffect|withEffect|afterEffect)$/
const startOf = (group: RNode | undefined) => {
  const t = group && getAttr(kidOf(parsIn(group)[0] ?? group, 'cTn') ?? group, 'nodeType')
  return t && EFFECT_START.test(t) ? t : undefined
}
/** the one plain delay a group of effects starts after (it follows the groups before it) */
const delayOf = (group: RNode) => {
  const conds = listed(kidOf(kidOf(group, 'cTn'), 'stCondLst'), 'cond')
  return conds.length === 1 && getAttr(conds[0], 'evt') === undefined && /^\d+$/.test(getAttr(conds[0], 'delay') ?? '') ? conds[0] : undefined
}

/**
 * What the click steps of the sequences say of their order, taken before effects are removed; the returned function
 * then makes it hold for those that are left: the first effect of a step or of a group starts as the one it takes
 * the place of did (on the click, after the previous one), and the groups after a group that went start as much
 * earlier as it took (the delay of the next one minus its own, as the file has them).
 */
export function keepSequences(timing: RNode): () => void {
  const fixes: (() => void)[] = []
  each(timing, (seq) => {
    if (local(seq.q) !== 'seq') return
    for (const click of parsIn(seq)) {
      const groups = parsIn(click).map((g) => ({ g, start: startOf(g), delay: Number(getAttr(delayOf(g) ?? g, 'delay') ?? NaN) }))
      fixes.push(() => {
        const left = new Set(parsIn(click))
        let earlier = 0
        let first = true
        groups.forEach((x, i) => {
          if (!left.has(x.g)) {
            const span = (groups[i + 1]?.delay ?? NaN) - x.delay
            if (span > 0) earlier += span
            return
          }
          const start = first ? groups[0].start : x.start
          first = false
          const effect = parsIn(x.g)[0]
          const cTn = effect && kidOf(effect, 'cTn')
          if (start && cTn && startOf(x.g) && startOf(x.g) !== start) setAttr(cTn, 'nodeType', start)
          const cond = delayOf(x.g)
          if (earlier && cond && x.delay >= earlier) setAttr(cond, 'delay', String(x.delay - earlier))
        })
      })
    }
  })
  return () => fixes.forEach((f) => f())
}

/** whether what `tgtEl` targets is a shape of `gone` (a shape, a paragraph of its text, ink, a bookmark of its media) */
function aimsAt(tgtEl: RNode | undefined, gone: Set<number>): boolean {
  let hit = false
  if (tgtEl) each(tgtEl, (n) => void (hit ||= gone.has(Number(getAttr(n, 'spid') ?? NaN))))
  return hit
}

const EMPTY_GOES = /^(childTnLst|tnLst|subTnLst|stCondLst|endCondLst|nextCondLst|prevCondLst|Choice|Fallback)$/

/**
 * Removes from the time node tree below `n` what `goes`; true when `n` is to go too: it goes itself, it is a list left
 * empty, a node whose children all went, a sequence nothing is left to start. `cut` is given what is removed.
 */
function pruneNode(n: RNode, goes: (x: RNode) => boolean, cut: (x: RNode) => void): boolean {
  const l = local(n.q)
  if (goes(n)) return true
  if (l === 'cond' || l === 'endSync') return false
  const lost = new Set<string>()
  n.c = n.c.filter((c) => {
    if (!isNode(c) || !pruneNode(c, goes, cut)) return true
    lost.add(local(c.q))
    cut(c)
    return false
  })
  if (!lost.size) return false
  if (EMPTY_GOES.test(l)) return !n.c.some(isNode)
  if (l === 'AlternateContent') return !kidOf(n, 'Choice')
  if (l === 'cTn') return lost.has('childTnLst') || lost.has('stCondLst')
  return (l === 'par' || l === 'seq' || l === 'excl') && lost.has('cTn')
}

/** `shape id:build group` of every effect there is */
export function builds(timing: RNode): Set<string> {
  const out = new Set<string>()
  each(timing, (n) => {
    const grp = local(n.q) === 'cTn' ? getAttr(n, 'grpId') : undefined
    if (grp !== undefined) each(n, (x) => getAttr(x, 'spid') !== undefined && out.add(`${getAttr(x, 'spid')}:${grp}`))
  })
  return out
}

/** what of a time node tree targets a shape of `gone`: an effect, a condition on a click of it */
export function aimedAt(gone: Set<number>): (n: RNode) => boolean {
  return (n) => {
    const l = local(n.q)
    if (l === 'cond' || l === 'endSync') return aimsAt(kidOf(n, 'tgtEl'), gone)
    const acts = kidOf(n, 'cBhvr') ?? kidOf(n, 'cMediaNode')
    return !!acts && aimsAt(kidOf(acts, 'tgtEl'), gone)
  }
}

/**
 * Prunes one `p:timing` of what `goes` (see `pruneNode`) and of the build entries that are then of nothing, those of
 * the shapes `gone` too; true when nothing is left of it.
 */
export function pruneTiming(timing: RNode, goes: (x: RNode) => boolean, gone: Set<number> = new Set(), cut: (x: RNode) => void = () => {}): boolean {
  const before = builds(timing)
  const settle = keepSequences(timing)
  let changed = false
  timing.c = timing.c.filter((c) => {
    if (!isNode(c) || local(c.q) !== 'tnLst') return true
    const drop = pruneNode(c, goes, (x) => ((changed = true), cut(x)))
    if (drop) cut(c)
    changed ||= drop
    return !drop
  })
  settle()
  const after = builds(timing)
  // a build entry goes with its shape, and with the last effect it was the entry of
  const dead = (e: RNode) => {
    const spid = getAttr(e, 'spid')
    const key = `${spid}:${getAttr(e, 'grpId')}`
    return gone.has(Number(spid ?? NaN)) || (before.has(key) && !after.has(key))
  }
  const bld = kidOf(timing, 'bldLst')
  if (bld) {
    const n = bld.c.length
    bld.c = bld.c.filter((c) => !(isNode(c) && dead(c)))
    if (bld.c.length !== n) {
      changed = true
      if (!bld.c.some(isNode)) timing.c = timing.c.filter((c) => c !== bld)
    }
  }
  return changed && !kidOf(timing, 'tnLst') && !kidOf(timing, 'bldLst')
}

/** takes every reference to a shape of `gone` out of the slide: animations, build entries, the ends of connectors */
function unaim(root: RNode, gone: Set<number>, cut: (x: RNode) => void) {
  const walk = (n: RNode) => {
    n.c = n.c.filter((c) => {
      if (!isNode(c)) return true
      const l = local(c.q)
      if ((l === 'stCxn' || l === 'endCxn') && gone.has(Number(getAttr(c, 'id') ?? NaN))) return false
      if (l === 'timing') {
        if (!pruneTiming(c, aimedAt(gone), gone, cut)) return true
        cut(c)
        return false
      }
      walk(c)
      return true
    })
  }
  walk(root)
}

// ---------------------------------------------------------------- what a shape points at

/** relationships to take away: a part, and the ids of those of its own */
type Cut = [part: string, ids: string[]]

/**
 * Takes the shapes `spids` out of a legacy drawing: the picture an object shows there is a picture of what was in it.
 * A shape is the one an object names when it is the only one of that id (`o:spid`, or `id` where it has none, as the
 * renderer finds it). Returns the drawing's relationships that only those shapes used. A drawing that would not be
 * written back as it is read, or one that another part shows too, is left as it is.
 */
async function cutVmlShapes(pkg: OpcPackage, drawing: string, spids: Set<string>): Promise<string[]> {
  const xml = await pkg.text(drawing)
  const nodes = parseRaw(xml)
  const root = rootEl(nodes)
  if (!root || serialize(nodes) !== xml) return []
  const found = new Map<string, RNode[]>()
  each(root, (n) => {
    const id = local(n.q) === 'shapetype' ? undefined : (getAttr(n, 'o:spid') ?? getAttr(n, 'id'))
    if (id !== undefined && spids.has(id)) found.set(id, [...(found.get(id) ?? []), n])
  })
  const gone = new Set([...found.values()].filter((same) => same.length === 1).map((same) => same[0]))
  if (!gone.size) return []
  // the values of the attributes that carry a namespace prefix: `o:relid`, `r:id`… name a relationship by one
  const namedIn = (n: RNode, out: Set<string>) => each(n, (x) => { for (const m of x.a.matchAll(/[\w.-]+:[\w.-]+\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) out.add(m[1] ?? m[2]) })
  const was = new Set<string>()
  for (const shape of gone) namedIn(shape, was)
  const drop = (n: RNode) => {
    n.c = n.c.filter((c) => !(isNode(c) && gone.has(c)))
    for (const c of n.c) if (isNode(c)) drop(c)
  }
  drop(root)
  const still = new Set<string>()
  namedIn(root, still)
  pkg.setPart(drawing, serialize(nodes))
  const rels = await pkg.rels(drawing)
  return [...was].filter((id) => rels.has(id) && !still.has(id))
}

/**
 * The diagram drawings that go with the relationships `out` of a part (`rels`: all of them). A diagram's drawing is
 * named by its data, not by the part that shows it: it goes with the data that named it, unless data that stays names
 * it too.
 */
export async function drawingsOf(pkg: OpcPackage, rels: Rels, out: Set<string>): Promise<string[]> {
  const named = async (going: boolean) => {
    const ids = new Set<string>()
    for (const r of rels.values()) {
      if (r.external || !r.type.endsWith('/diagramData') || out.has(r.id) !== going || !pkg.has(r.target)) continue
      for (const m of (await pkg.text(r.target)).matchAll(/\brelId\s*=\s*["']([^"']+)["']/g)) if (rels.get(m[1])?.type.endsWith('/diagramDrawing')) ids.add(m[1])
    }
    return ids
  }
  const kept = await named(false)
  return [...(await named(true))].filter((id) => !kept.has(id))
}

/**
 * Removes from `slide` what points at its deleted shapes, and from its legacy drawing their pictures. Returns the
 * relationships to take away (those of deleted shapes that nothing names any more), and whether an element noted as
 * deleted is in fact not on the slide (undo may have brought every one back).
 */
async function pruneSlide(pkg: OpcPackage, slide: string, noted: Set<string>, holders: () => Promise<(part: string) => number>): Promise<{ cut: Cut[]; deleted: boolean }> {
  const xml = await pkg.text(slide)
  const nodes = parseRaw(xml)
  const root = rootEl(nodes)!
  const present = new Set<number>()
  each(root, (n) => local(n.q) === 'cNvPr' && present.add(Number(getAttr(n, 'id') ?? NaN)))
  const gone = new Set(deletedIds(noted).filter((id) => !present.has(id)))
  const prefixes = relPrefixes(xml)
  // (what an animation that goes names: the sound it plays)
  const loose = new Set<string>()
  if (gone.size) {
    const was = serialize(nodes)
    unaim(root, gone, (x) => relIdsIn(x, prefixes, loose))
    const now = serialize(nodes)
    if (now !== was) pkg.setPart(slide, now)
  }
  const named = namedIn(serialize(nodes))
  const rels = await pkg.rels(slide)
  const out = new Set<string>()
  for (const id of loose) if (rels.has(id) && !named.has(id)) out.add(id)
  for (const k of noted) {
    if (k[0] !== '@') continue
    const at = k.indexOf(' ')
    const id = k.slice(1, at)
    if (rels.get(id)?.target === k.slice(at + 1) && !named.has(id)) out.add(id)
  }
  for (const id of await drawingsOf(pkg, rels, out)) out.add(id)
  const cut: Cut[] = []
  // The legacy drawing holds the pictures of all the slide's objects: the shape of a deleted one goes from it (unless
  // an object that stays names that shape too, as a duplicate does), and the drawing itself with the last object.
  const spids = new Set([...noted].filter((k) => k.startsWith('vml ')).map((k) => k.slice(4)))
  if (spids.size) {
    let objects = false
    each(root, (n) => {
      const spid = vmlShapeOf(n)
      if (spid === undefined) return
      objects = true
      spids.delete(spid)
    })
    for (const r of rels.values()) {
      if (r.external || !r.type.endsWith('/vmlDrawing') || !pkg.has(r.target)) continue
      if (!objects) {
        if (!named.has(r.id)) out.add(r.id)
      } else if (spids.size && (await holders())(r.target) === 1) {
        const ids = await cutVmlShapes(pkg, r.target, spids)
        if (ids.length) cut.push([r.target, ids])
      }
    }
  }
  if (out.size) cut.push([slide, [...out]])
  return { cut, deleted: gone.size > 0 }
}

/**
 * Removes from `pkg` what is left of the shapes deleted from its slides `slides`: the references to them in the
 * slide, the relationships only they used, and the parts (with their content types) that nothing leads to then. A
 * slide that lost nothing is not written. True when the document holds a deletion (of an element or of a slide),
 * whether or not anything was left to remove.
 */
export async function dropDeleted(pkg: OpcPackage, slides: string[], deleted: Deleted): Promise<boolean> {
  const cut: Cut[] = []
  let any = !!deleted.get(SLIDES)?.size
  // (counted once, whatever the number of slides that ask: no slide's pruning changes a relationship before the cut)
  let counted: Promise<(part: string) => number> | undefined
  const holders = () => (counted ??= pkg.holders())
  for (const slide of slides) {
    const noted = deleted.get(slide)
    if (!noted?.size || !pkg.has(slide)) continue
    const done = await pruneSlide(pkg, slide, noted, holders)
    cut.push(...done.cut)
    any ||= done.deleted
  }
  if (cut.length) await pkg.dropOrphaned(async () => { for (const [part, ids] of cut) await pkg.removeRels(part, ids) })
  return any
}

/**
 * Removes the package's thumbnail: a picture of the document as it was, which may show what has since been deleted.
 * (Nothing here draws a new one.)
 */
export async function dropThumbnail(pkg: OpcPackage): Promise<void> {
  const ids = [...(await pkg.rels('')).values()].filter((r) => r.type.endsWith('/metadata/thumbnail')).map((r) => r.id)
  if (ids.length) await pkg.dropOrphaned(() => pkg.removeRels('', ids))
}

/** what was noted of slide `from`, said of its copy `to`: the same ids, the parts the copy's relationships lead to */
export function notedOfCopy(noted: Set<string>, from: Rels, to: Rels): Set<string> {
  return new Set(
    [...noted].map((k) => {
      if (k[0] !== '@') return k
      const at = k.indexOf(' ')
      const id = k.slice(1, at)
      const there = to.get(id)
      return from.get(id)?.target === k.slice(at + 1) && there && dirOf(there.target) === dirOf(from.get(id)!.target) ? `@${id} ${there.target}` : k
    }),
  )
}

// ---------------------------------------------------------------- snapshots

/**
 * A file a collaboration joins from keeps what was deleted (the others can still take the deletion back), and says
 * here what that is: a copy that opens it saves what theirs do. And where the shapes were that comments go with
 * (`places`), so that it shows those where the others do. No relationship leads to the part; a save that is not for
 * that removes it.
 */
export const DELETED_PART = 'office-engine/deleted.xml'

export function writeDeleted(pkg: OpcPackage, deleted: Deleted, places: Gone[] = []) {
  if (!deleted.size && !places.length) return
  const list = [...deleted].map(([slide, noted]) => [slide, [...noted]])
  pkg.setPart(DELETED_PART, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<deleted xmlns="urn:office-engine:deleted"${places.length ? ` places="${escAttr(JSON.stringify(places))}"` : ''}>${escText(JSON.stringify(list))}</deleted>`)
}

/** the note of the part; nothing noted when there is none. Throws when the part is there and is not a note. */
export async function readDeleted(pkg: OpcPackage): Promise<Deleted> {
  if (!pkg.has(DELETED_PART)) return new Map()
  const root = parseXml(await pkg.text(DELETED_PART))
  const list: unknown = JSON.parse(root.t)
  const entry = (e: unknown): e is [string, string[]] => Array.isArray(e) && typeof e[0] === 'string' && Array.isArray(e[1]) && e[1].every((k) => typeof k === 'string')
  if (root.n !== 'deleted' || !Array.isArray(list) || !list.every(entry)) throw new Error(`The file is damaged: ${DELETED_PART} cannot be read`)
  return new Map(list.map(([slide, noted]) => [slide, new Set(noted)]))
}

/** the places the part says; none when there is none, or what it says is none */
export async function readPlaces(pkg: OpcPackage): Promise<Gone[]> {
  try {
    const all: unknown = pkg.has(DELETED_PART) ? JSON.parse(parseXml(await pkg.text(DELETED_PART)).a.places ?? '[]') : []
    return Array.isArray(all) ? all.filter((x): x is Gone => Array.isArray(x) && typeof x[0] === 'string' && [x[1], x[2], x[3]].every((v) => Number.isFinite(v))) : []
  } catch {
    return []
  }
}
