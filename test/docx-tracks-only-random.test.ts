/**
 * Every command of the editor in made-up documents that take tracked changes only: whatever was done, the saved file
 * with all its changes rejected is the document as it was, texts and structure (#296).
 * More of them: SEEDS=2000 bun test test/docx-tracks-only-random.test.ts
 */
import { expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import type { DocxEditor } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import { plen, type Pos, type RRun, type Sel } from '../src/react/edit/rich'
import { Rng } from './collab-fuzz-lib'
import { load } from './docx-table-harness'
import { madeUp, PNG, rejected, said, type Seen } from './docx-tracks-only'

// (a picture's size is read by the browser's Image, and a drag makes its own DataTransfer: the tests have neither)
;(globalThis as Record<string, unknown>).Image ??= class {
  naturalWidth = 1
  naturalHeight = 1
  onload?: () => void
  set src(_: string) {
    queueMicrotask(() => this.onload?.())
  }
}
class Data {
  files: File[] = []
  private kept = new Map<string, string>()
  setData = (type: string, text: string) => void this.kept.set(type, text)
  getData = (type: string) => this.kept.get(type) ?? ''
}
;(globalThis as Record<string, unknown>).DataTransfer ??= Data

type Doc = Awaited<ReturnType<typeof load>>
interface Turn {
  ed: DocxEditor
  sel: Sel
  rng: Rng
  /** a place in the document */
  pos: () => Pos
  clipboard: Data
}
type Command = (t: Turn) => unknown

/** the methods of the editor that can be called from outside it */
type Method = NonNullable<{ [K in keyof DocxEditor]: DocxEditor[K] extends (...a: never[]) => unknown ? K : never }[keyof DocxEditor]>
/** what is no command: it asks something, or is a step of one, or what a room and the view call when something was done */
type NoCommand =
  | 'all' | 'allSelected' | 'arrow' | 'asIfNever' | 'author' | 'beyond' | 'cameBack' | 'carry' | 'carryOver' | 'cellRange' | 'changeCount' | 'changesElsewhere' | 'changesHere' | 'clearPending' | 'cmp' | 'commentParas' | 'commentPlaces' | 'commentRange' | 'composed' | 'count' | 'countSent' | 'drawChanges' | 'onTyped' | 'paraShape' | 'passed' | 'recorded' | 'seen' | 'unseen'
  | 'backspaceAtStart' | 'defaultRun' | 'deleteAcross' | 'deleteApart' | 'inPlainControl' | 'mayJoin' | 'deleteAtEnd' | 'deleting' | 'drag' | 'dropRedo' | 'enterAtEmpty' | 'enterAtStart' | 'find' | 'finishAllSent' | 'floating' | 'inRange' | 'extendTo' | 'floatIn' | 'flushHeld' | 'forgetCommand' | 'goTo' | 'gridded' | 'heightAt' | 'heldParas' | 'hfed' | 'hold' | 'holdLink' | 'inHistory' | 'join' | 'joined' | 'keepsLines' | 'leaveLines' | 'linkPast' | 'locate' | 'lookInto'
  | 'moved' | 'moveOf' | 'movesRead' | 'next' | 'noteMarks' | 'onSelection' | 'paged' | 'para' | 'parasUntouched' | 'pasOf' | 'pendingStyle' | 'posOf' | 'prev' | 'refused' | 'refusedPictures' | 'remoteEdit' | 'removable' | 'remove' | 'replace' | 'replaying'
  | 'replaceBlocks' | 'restartable' | 'restore' | 'sameNow' | 'selectAll' | 'selectObject' | 'settle' | 'settleAllSent' | 'settleSent' | 'span' | 'split' | 'state' | 'styleKey' | 'styled' | 'subscribeState' | 'taskBox' | 'textOf' | 'textStart' | 'together' | 'tookAway' | 'touchedBy'
  | 'tracks' | 'unnumbered' | 'widthAt' | 'without' | 'withRuns' | 'within'
const PIC = () => new File([PNG], 'p.png', { type: 'image/png' })
const HTML = [
  '<h1>Head</h1><ul><li>one<ul><li>two</li></ul></li></ul><p align="right">tail</p>',
  '<table><tr><td bgcolor="#ff0000">e</td><td>f</td></tr><tr><td><ul><li>g</li></ul></td><td>h</td></tr></table>',
  '<table><tr><td>e</td><td>f</td><td>g</td><td>h</td></tr></table><p>after</p>',
  '<b>bold</b> and <a href="https://example.com">a link</a>',
  `<p>x <img src="data:image/png;base64,${Buffer.from(PNG).toString('base64')}"> y</p>`,
]
/** Every command of the editor: one added later has to be given here (or above), or the types are wrong. */
const COMMANDS: Record<Exclude<Method, NoCommand>, Command> = {
  toggle: (t) => t.ed.toggle(t.rng.pick(['b', 'i', 'u', 'strike'] as const)),
  toggleScript: (t) => t.ed.toggleScript(t.rng.pick(['sup', 'sub'] as const)),
  setFont: (t) => t.ed.setFont('Courier New'),
  setSize: (t) => t.ed.setSize(t.rng.pick([8, 40])),
  growFont: (t) => t.ed.growFont(t.rng.pick([1, -1] as const)),
  setColor: (t) => t.ed.setColor(t.rng.pick(['#ff0000', null])),
  setHighlight: (t) => t.ed.setHighlight('#ffff00'),
  format: (t) => t.ed.format({ b: true }, { b: true }),
  clearFormat: (t) => t.ed.clearFormat(),
  copyFormat: (t) => t.ed.copyFormat(),
  applyPainter: (t) => t.ed.applyPainter(),
  copyKeyFormat: (t) => t.ed.copyKeyFormat(),
  pasteKeyFormat: (t) => t.ed.pasteKeyFormat(),
  setPara: (t) => t.ed.setPara(...t.rng.pick([[{ align: 'center' }, { align: 'center' }], [{ line: 2 }, { line: 2, lineRule: 'auto' }], [{ before: 20 }, { before: 20 }], [{ pageBreak: true }]] as Parameters<DocxEditor['setPara']>[])),
  setList: (t) => t.ed.setList(t.rng.pick(['bullet', 'number', null] as const)),
  restartList: (t) => t.ed.restartList(),
  toggleList: (t) => t.ed.toggleList(t.rng.pick(['bullet', 'number'] as const)),
  setShape: (t) => {
    const at = t.ed.paraShape(t.sel)
    if (at) t.ed.setShape(at.paras, t.rng.pick([{ before: 7 }, { left: 30, first: -12 }, { line: 20, rule: 'exact' }]))
  },
  toggleSpace: (t) => t.ed.toggleSpace(t.rng.pick(['before', 'after'] as const)),
  space: (t) => t.ed.space(t.rng.pick(['before', 'after'] as const), t.rng.chance(0.5)),
  indent: (t) => t.ed.indent(t.rng.pick([1, -1] as const)),
  applyCanon: (t) => t.ed.applyCanon(t.rng.pick(['h1', 'h3', 'title', 'normal'] as const)),
  updateStyle: (t) => t.ed.updateStyle(t.rng.pick(['@h1', 'Heading1', 'Normal'])),
  tab: (t) => t.ed.tab(t.sel, t.rng.chance(0.3)),
  insertPageBreak: (t) => t.ed.insertPageBreak(),
  insertTable: (t) => t.ed.insertTable(2, 2),
  tableOp: (t) => t.ed.tableOp(t.rng.pick(['rowAbove', 'rowBelow', 'colLeft', 'colRight', 'delRow', 'delCol', 'delTable'] as const)),
  mergeCells: (t) => t.ed.mergeCells(),
  unmergeCell: (t) => t.ed.unmergeCell(),
  setCellBorders: (t) => t.ed.setCellBorders('all'),
  setCellShade: (t) => t.ed.setCellShade('#00ff00'),
  setCellVAlign: (t) => t.ed.setCellVAlign('bottom'),
  distributeColumns: (t) => t.ed.distributeColumns(),
  setColumnWidths: (t) => t.ed.setColumnWidths(Number(t.sel.a.pa.split('.')[0]), [50, 90]),
  setPage: (t) => t.ed.setPage({ mt: 20, cols: 2 }),
  setHeaderFooter: (t) => t.ed.setHeaderFooter({ titlePg: true }),
  setTracking: (t) => t.ed.setTracking(false),
  review: (t) => t.ed.review(t.rng.chance(0.5), t.rng.chance(0.5)),
  reviewAll: (t) => t.ed.reviewAll(t.rng.chance(0.5)),
  gotoChange: (t) => t.ed.gotoChange(t.rng.pick([1, -1] as const)),
  setLink: (t) => t.ed.setLink(t.rng.pick(['https://example.com/a', '#b101', null])),
  insertImages: (t) => t.ed.insertImages([PIC()]),
  replaceImage: (t) => t.ed.replaceImage(PIC()),
  resizeImage: (t) => t.ed.resizeImage(t.rng.pick([0.5, 'fit'] as const)),
  setImageSize: (t) => t.ed.setImageSize(20, 30),
  imageOriginal: (t) => t.ed.imageOriginal(300, 200),
  setAltText: (t) => t.ed.setAltText('a dot'),
  deleteSelection: (t) => t.ed.deleteSelection(),
  insertText: (t) => t.ed.insertText(t.rng.pick(['new', ' ', '\u00a0', '\u2011', 'two\nlines'])),
  replaceText: (t) => t.sel.a.pa === t.sel.f.pa && t.ed.replaceText(t.sel.a.pa, Math.min(t.sel.a.o, t.sel.f.o), Math.max(t.sel.a.o, t.sel.f.o), t.rng.pick(['found', ''])),
  replaceAll: (t) => t.sel.a.pa === t.sel.f.pa && t.ed.replaceAll([{ pa: t.sel.a.pa, a: Math.min(t.sel.a.o, t.sel.f.o), b: Math.max(t.sel.a.o, t.sel.f.o) }], t.rng.pick(['all', ''])),
  changeCase: (t) => t.ed.changeCase(),
  setCase: (t) => t.ed.setCase(t.rng.pick(['lower', 'title', 'upper'] as const)),
  again: (t) => t.ed.again(),
  undo: (t) => t.ed.undo(),
  redo: (t) => t.ed.redo(),
  copy: (t) => t.ed.copy(t.sel, (t.clipboard = new Data()) as unknown as DataTransfer, t.rng.chance(0.5)),
  pasteRich: (t) => {
    let data = t.clipboard
    if (t.rng.chance(0.5)) {
      data = new Data()
      if (t.rng.chance(0.15)) data.files = [PIC()]
      else data.setData('text/html', t.rng.pick(HTML))
    }
    t.ed.pasteRich(t.sel, data as unknown as DataTransfer)
  },
  markComment: (t) => {
    const range = t.ed.commentRange(t.sel)
    if (range) t.ed.markComment('0A0A0A0A', range)
  },
}

/** what the keyboard and the mouse do to text, beside the methods */
const HANDS: Record<string, Command> = {
  typed: (t) => opInsert(t.ed, t.sel, t.rng.pick(['x', 'word', ' ']), { label: 'type' }),
  // (as the keyboard types it: an address becomes a link, quotes and dashes those of the language)
  asYouType: (t) => {
    t.ed.autoFormat = { links: true, typography: true, lang: 'en' }
    let at: Sel = t.sel
    for (const c of t.rng.pick(['www.a.example ', '"q" ', 'a--b ', '1/2 ', ' 1st ', '.example/x ', '(c) ', 'st ', '2 '])) {
      opInsert(t.ed, at, c)
      at = t.ed.input.caret ?? at
      t.ed.onTyped(at.a, c)
      at = t.ed.input.caret ?? at
    }
  },
  lineBreak: (t) => opInsert(t.ed, t.sel, '\n', { label: 'linebreak' }),
  enter: (t) => opEnter(t.ed, t.sel),
  backspace: (t) => opBackspace(t.ed, t.sel, t.rng.chance(0.2)),
  forward: (t) => opDeleteForward(t.ed, t.sel, t.rng.chance(0.2)),
  deleted: (t) => opDelete(t.ed, t.sel),
  dragged: (t) => (t.ed.input as unknown as { move(src: Sel, to: Pos, copy: boolean): void }).move(t.sel, t.pos(), t.rng.chance(0.3)),
  pastedText: (t) => opInsertRuns(t.ed, t.sel, [[{ t: 'text', text: 'plain' } as RRun], [{ t: 'text', text: 'lines' } as RRun]]),
}

/** the paragraphs that take text, with their addresses, cells included */
function places(ed: DocxEditor, blocks: Block[], at = ''): { pa: string; n: number }[] {
  return blocks.flatMap((b, i) => {
    const pa = `${at}${i}`
    if (b.t === 'tbl') return at ? [] : b.rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => places(ed, c.blocks, `${pa}.${ri}.${ci}.`)))
    return b.t === 'p' && ed.para(pa) ? [{ pa, n: plen(b.runs as RRun[]) }] : []
  })
}

/** where a command is given: a caret, a part of a paragraph, an object, several paragraphs, cells or all there is */
function choose(d: Doc, rng: Rng): Sel | undefined {
  const all = places(d.ed, d.blocks)
  if (!all.length) return undefined
  const x = rng.pick(all)
  const pos = (y: { pa: string; n: number }): Pos => ({ pa: y.pa, o: rng.chance(0.25) ? 0 : rng.chance(0.25) ? y.n : rng.int(y.n + 1) })
  const a = pos(x)
  const kind = rng.int(10)
  if (kind < 3) return { a, f: a }
  if (kind < 6) return { a, f: pos(x) }
  if (kind < 7) return { a: { pa: x.pa, o: Math.max(0, a.o - 1) }, f: { pa: x.pa, o: Math.min(x.n, Math.max(1, a.o)) } }
  if (kind < 9) {
    const near = all[Math.min(all.length - 1, all.indexOf(x) + rng.range(1, 3))]
    return rng.chance(0.5) ? { a, f: pos(near) } : { a: pos(near), f: a }
  }
  return d.ed.all() ?? { a, f: a }
}

const ACTS = { ...COMMANDS, ...HANDS }
const NAMES = Object.keys(ACTS) as (keyof typeof ACTS)[]
/** what changes text, and is taken: half of all */
const OFTEN = [...Object.keys(HANDS), 'dragged', 'copy', 'copy', 'pasteRich', 'pasteRich', 'pasteRich', 'undo', 'redo', 'insertImages', 'insertText', 'replaceText', 'deleteSelection'] as (keyof typeof ACTS)[]

/** one document and some commands, those of `skip` left out; what went wrong */
async function check(seed: number, seen: Seen, skip = new Set<number>()): Promise<{ wrong?: string; steps: string[] }> {
  const file = await madeUp(new Rng(seed), seen)
  const want = await rejected(file)
  const d = await load(file)
  const steps: string[] = []
  // (an edit the worker refuses is told there, and nowhere else)
  const told = console.error
  let failed: string | undefined
  console.error = (...a: unknown[]) => void (failed ??= a.map(String).join(' '))
  d.ed.author = () => 'Me'
  d.ed.tracking = d.ed.tracksOnly = true
  let clipboard = new Data()
  const n = new Rng(seed * 7).range(1, 9)
  try {
    for (let i = 0; i < n; i++) {
      const rng = new Rng(seed * 1000 + i)
      const name = rng.pick(rng.chance(0.55) ? OFTEN : NAMES)
      const sel = choose(d, rng)
      if (skip.has(i) || !sel) continue
      d.ed.input.lastSel = sel
      const t: Turn = { ed: d.ed, sel, rng, pos: () => (choose(d, rng) ?? sel).a, clipboard }
      const before = JSON.stringify(said(d.blocks))
      steps.push(`${i} ${name} ${sel.a.pa}:${sel.a.o}-${sel.f.pa}:${sel.f.o}`)
      await ACTS[name](t)
      clipboard = t.clipboard
      // (a paste stores its links and pictures first)
      for (let k = 0; k < 3; k++) await d.settle()
      if (JSON.stringify(said(d.blocks)) !== before) seen.set(`did ${name}`, (seen.get(`did ${name}`) ?? 0) + 1)
      if (!d.ed.tracking) return { wrong: 'tracking is off', steps }
    }
    const out = await d.save()
    const got = await rejected(out)
    if (failed) return { wrong: failed, steps }
    const diff = [...got, ...want].findIndex((_, i) => JSON.stringify(got[i]) !== JSON.stringify(want[i]))
    if (diff < 0) return { steps }
    return { wrong: `block ${diff} of ${want.length} (now ${got.length})\n  was ${JSON.stringify(want[diff])}\n  is  ${JSON.stringify(got[diff])}`, steps }
  } catch (e) {
    return { wrong: e instanceof Error ? (e.stack ?? e.message) : String(e), steps }
  } finally {
    console.error = told
    d.close()
  }
}

/** the ones that found something */
const FOUND = [218, 268, 296, 534, 542, 826, 886, 1155, 1253, 1293, 1339, 1376, 1523, 1541, 1583, 1623, 1780, 1781, 1820, 1839, 1843, 1856, 1921, 2051, 2094, 2451, 20236, 20633, 30178, 30412, 31425, 50546, 70105, 71324, 100443]

test('whatever is done to a document that takes tracked changes only, rejecting all of it gives the document back', async () => {
  const [from, n] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 40)]
  const seeds = [...(process.env.SEEDS ? [] : FOUND), ...Array.from({ length: n }, (_, i) => from + i)]
  const seen: Seen = new Map()
  const failed: string[] = []
  for (const seed of seeds) {
    let r = await check(seed, seen)
    if (!r.wrong) continue
    // (only the commands it takes)
    const skip = new Set<number>()
    for (let i = 0; i < 9; i++) {
      const less = await check(seed, new Map(), new Set([...skip, i]))
      if (less.wrong) skip.add(i), (r = less)
    }
    failed.push(`seed ${seed}: ${r.steps.join(', ')}\n  ${r.wrong}`)
  }
  if (failed.length) console.log(`${failed.length} of ${seeds.length}\n${failed.slice(0, 25).join('\n\n').slice(0, Number(process.env.SHOW ?? 12_000))}`)
  if (process.env.SEEN) console.log(Object.fromEntries([...seen].sort()))
  expect(failed.length).toBe(0)
  if (seeds.length < 60) return
  // (what is put in, taken out and carried did happen, in documents that have what may be in the way)
  for (const name of ['typed', 'enter', 'deleted', 'dragged', 'pasteRich', 'insertText', 'insertImages', 'insertTable', 'undo']) expect([name, seen.has(`did ${name}`)]).toEqual([name, true])
  // (what is refused is refused: nothing of these was ever done)
  for (const name of ['setPara', 'setShape', 'toggleSpace', 'setList', 'indent', 'applyCanon', 'mergeCells', 'unmergeCell', 'setCellShade', 'setColumnWidths', 'insertPageBreak', 'setPage', 'restartList', 'review', 'reviewAll']) expect([name, seen.has(`did ${name}`)]).toEqual([name, false])
}, 3_600_000)
