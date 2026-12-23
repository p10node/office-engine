/**
 * Seeded convergence fuzzer of the XLSX and PPTX collaboration (harness: collab-fuzz-lib.ts).
 *
 *   bun test test/collab-fuzz-xlsx-pptx.test.ts                 default: FUZZ_SEEDS seeds per format, every family on
 *   FUZZ_SEEDS=500 FUZZ_FROM=1000 bun test …                    more seeds / another range
 *   FUZZ_SEED=17 FUZZ_FORMAT=xlsx bun test …                    one seed, verbose
 *   FUZZ_OPS=60 bun test …                                      actions per run (default 30)
 *   FUZZ_KNOWN=1 bun test …                                     also the families of known bugs (none today: KNOWN_BROKEN in collab-fuzz-lib.ts)
 *   FUZZ_KNOWN=<name>,<name> bun test …                         only those
 *   FUZZ_NOSHRINK=1                                             print the failing run as it was found
 *   FUZZ_SNAPS=1                                                the server takes snapshots as it goes, and new replicas
 *                                                               join from them
 *   FUZZ_SAVES=1                                                replicas save now and then along the way
 *   FUZZ_JOINED=40                                              seeds of the run with both (the second test; 0: none)
 *   FUZZ_BASE=excel                                             XLSX: the runs start from the workbook with its numbers
 *                                                               written as Excel writes them (the third test does)
 *   FUZZ_WIDE=1                                                 the wider families too: sheets added, copied, moved and
 *                                                               deleted, replies, fills, grid lines; pictures, slides
 *                                                               copied and hidden, table cells (the fourth test has them)
 *
 * (DOCX: test/collab-fuzz-docx.test.ts on the same harness, and the timer-driven test/collab-docx.test.ts.) A failure prints the seed, the minimal action trace (delta debugging over
 * the events, deliveries and connection drops included) and the first differing part.
 */
import { describe, expect, test } from 'bun:test'
import { firstDiff, formatFailure, formats, parseKnown, replayDoc, runSeed, runTrace, shrink, type Ev, type Format } from './collab-fuzz-lib'

const env = (k: string) => process.env[k]
const known = parseKnown(env('FUZZ_KNOWN'))
const one = env('FUZZ_SEED') !== undefined ? Number(env('FUZZ_SEED')) : undefined
const nSeeds = Number(env('FUZZ_SEEDS') ?? 100)
const first = Number(env('FUZZ_FROM') ?? 1)
const ops = Number(env('FUZZ_OPS') ?? 30)
const only = env('FUZZ_FORMAT') as Format | undefined
const snapshots = env('FUZZ_SNAPS') === '1'
const saves = env('FUZZ_SAVES') === '1'
const nJoined = Number(env('FUZZ_JOINED') ?? 40)
const base = env('FUZZ_BASE')
const wide = env('FUZZ_WIDE') === '1'

/**
 * Seeds that failed with snapshots and saves before what they found was fixed. XLSX: an operation taken back that the
 * newcomer held no record of (59, 68, 124), comments the file gave back otherwise than the room held them (1, 112, 164,
 * 178, 305), lists and rows written by what the opened file had (31, 91, 116, 346, 824), a filter named by a save
 * and taken back since (93), a formula written with the value the file cached (7356: see the scenario below). PPTX: a text edited again by reference to runs the newcomer's file no longer had (8, 18,
 * 28), an operation taken back (31), comments (17, 24), a shape inserted on a slide left without one (48), lists (1,
 * 2, 12).
 */
const JOINED: Record<string, number[]> = { xlsx: [1, 31, 59, 68, 91, 93, 112, 116, 124, 164, 178, 305, 346, 824, 7356, 12197, 12762], pptx: [1, 2, 8, 12, 17, 18, 24, 28, 31, 48] }

/**
 * Seeds that failed with the wider families (`FUZZ_WIDE=1`), snapshots and saves. XLSX: a reply set before its thread
 * (14), the filters of two sheets listed in another order after a sheet moved (173), a sheet's view spelled otherwise
 * by a copy that made it and one that read it (6, 85), a recalculation asked for by a sheet that was deleted since
 * (242), a sheet copied while a formula typed there was taken back (186). PPTX: a slide copied while a picture was on
 * its way to it (64, 113).
 */
const WIDE: Record<string, number[]> = { xlsx: [6, 14, 85, 173, 186, 242], pptx: [64, 113] }

/**
 * Seeds that failed with settings of their own. XLSX: formulas that read each other in a circle (20479: 90 actions;
 * 30410: the workbook as Excel spells it, 60 actions), of which a copy that joined later held another value. PPTX: a
 * thread set while somebody answers it (5263: 60 actions).
 */
const OWN: { format: Format; seed: number; ops: number; base?: string; wide?: boolean }[] = [
  { format: 'xlsx', seed: 20479, ops: 90 },
  { format: 'xlsx', seed: 30410, ops: 60, base: 'excel' },
  { format: 'pptx', seed: 5263, ops: 60, wide: true },
]

/**
 * Seeds that failed on the workbook that spells its numbers as Excel does (`FUZZ_BASE=excel`), without snapshots: two
 * edits made at once, a number typed over with a text and a number typed in an empty cell of the same column. A formula
 * that counts the numbers of the column got another value and its own again in the copy that applied the first edit
 * before the second, and kept its value in the others: written again there (`1.1`), left as the file has it here
 * (`1.1000000000000001`).
 */
const EXCEL = [752, 2525, 3488]

describe('collab fuzz xlsx/pptx', () => {
  for (const format of formats) {
    if (only && only !== format) continue
    // (another file to start from is the XLSX driver's)
    const variant = format === 'xlsx' && base ? { base } : {}
    const seeds = one !== undefined ? [one] : Array.from({ length: nSeeds }, (_, i) => first + i)
    test(`${format}: ${seeds.length} seeds converge, replay and lose nothing (known bugs ${known ? JSON.stringify(known) : 'off'})`, async () => {
      const failures: string[] = []
      for (const seed of seeds) {
        const f = await runSeed(format, seed, { ops, known, verbose: one !== undefined, snapshots, saves, wide, ...variant })
        if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
      }
      if (failures.length) console.log(`${failures.length} of ${seeds.length} seeds failed\n\n` + failures.slice(0, 8).join('\n\n'))
      expect(failures.length).toBe(0)
    }, 600_000)

    // The same runs with a server that takes snapshots as it goes (a new replica joins from each: it opens the document
    // saved then, and holds what the others hold) and replicas that save along the way (what a copy saves later is what
    // one that never saved does). Seeds of a range of their own: a failure found here is rerun with FUZZ_SNAPS=1
    // FUZZ_SAVES=1 FUZZ_SEED=….
    const joined = one !== undefined || snapshots || saves || base || wide ? [] : [...new Set([...JOINED[format], ...Array.from({ length: nJoined }, (_, i) => first + i)])]
    test.skipIf(!joined.length)(`${format}: ${joined.length} seeds with server snapshots and saves along the way`, async () => {
      const failures: string[] = []
      for (const seed of joined) {
        const f = await runSeed(format, seed, { ops, known, snapshots: true, saves: true })
        if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
      }
      if (failures.length) console.log(`${failures.length} of ${joined.length} seeds failed\n\n` + failures.slice(0, 8).join('\n\n'))
      expect(failures.length).toBe(0)
    }, 600_000)

    // XLSX, from a workbook as Excel saves one: its numbers are not spelled as this engine spells them, so a cell one
    // replica writes again and another leaves as the file has it differs in the bytes, where the usual file (written by
    // this engine's own rules) hides it. The seeds that once failed as they did (plain), then a range with snapshots
    // and saves.
    const excel = format !== 'xlsx' || one !== undefined || snapshots || saves || base || wide ? [] : [...EXCEL.map((seed) => ({ seed, plain: true })), ...Array.from({ length: nJoined }, (_, i) => ({ seed: first + i, plain: false }))]
    test.skipIf(!excel.length)(`${format}: ${excel.length} seeds on a workbook that spells its numbers as Excel does`, async () => {
      const failures: string[] = []
      for (const { seed, plain } of excel) {
        const f = await runSeed(format, seed, { ops, known, snapshots: !plain, saves: !plain, base: 'excel' })
        if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
      }
      if (failures.length) console.log(`${failures.length} of ${excel.length} seeds failed\n\n` + failures.slice(0, 8).join('\n\n'))
      expect(failures.length).toBe(0)
    }, 600_000)

    // The wider families (what the list of sheets or of slides goes through, replies, pictures…), with snapshots and
    // saves: the seeds that once failed, then a range.
    const wider = one !== undefined || snapshots || saves || base || wide ? [] : [...new Set([...WIDE[format], ...Array.from({ length: nJoined }, (_, i) => first + i)])]
    test.skipIf(!wider.length)(`${format}: ${wider.length} seeds with the wider families, server snapshots and saves along the way`, async () => {
      const failures: string[] = []
      for (const seed of wider) {
        const f = await runSeed(format, seed, { ops, known, snapshots: true, saves: true, wide: true })
        if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
      }
      if (failures.length) console.log(`${failures.length} of ${wider.length} seeds failed\n\n` + failures.slice(0, 8).join('\n\n'))
      expect(failures.length).toBe(0)
    }, 600_000)

    const own = one !== undefined || snapshots || saves || base || wide ? [] : OWN.filter((x) => x.format === format)
    test.skipIf(!own.length)(`${format}: ${own.length} seeds that once failed with settings of their own`, async () => {
      const failures: string[] = []
      for (const x of own) {
        const f = await runSeed(format, x.seed, { ops: x.ops, known, snapshots: true, saves: true, ...(x.base ? { base: x.base } : {}), ...(x.wide ? { wide: true } : {}) })
        if (f) failures.push(formatFailure(env('FUZZ_NOSHRINK') ? f : await shrink(f)))
      }
      if (failures.length) console.log(`${failures.length} of ${own.length} seeds failed\n\n` + failures.slice(0, 8).join('\n\n'))
      expect(failures.length).toBe(0)
    }, 600_000)
  }

  // A scripted scenario that has no oracle in the random runs (were every replica to do the same wrong thing, they would
  // converge): the net effect of "insert rows, delete other rows, undo the insert" must be that of the delete alone.
  test.skipIf(!!only && only !== 'xlsx')('xlsx scenario: undo of an own insertRows after a later local delete deletes the rows it inserted', async () => {
    const act = (a: Record<string, unknown>): Ev => ({ k: 'act', who: 0, a: { fam: 'x', ...a } })
    const sync: Ev[] = [{ k: 'deliver', who: 0, dir: 'up' }, { k: 'deliver', who: 0, dir: 'down' }]
    const insert = act({ fam: 'insRows', sheet: 0, at: 6, n: 2 })
    const del = act({ fam: 'delRows', sheet: 0, at: 1, n: 1 })
    const undo = act({ fam: 'undo' })
    const got = await replayDoc('xlsx', [insert, ...sync, del, ...sync, undo, ...sync], 1)
    const expected = await replayDoc('xlsx', [del, ...sync], 1)
    const df = firstDiff(expected.doc, got.doc)
    expect(df ? `${df.part}: ${df.diff}` : null).toBeNull()
  })
  // A formula computed again to the value it has, by a collaborator's edit, while an edit of one's own is pending: the
  // pending edit set the formula's save mark, and takes it along when it is rolled back (rows deleted on another sheet
  // force the rebase). The formula was then saved with the value the file had cached for it.
  test.skipIf(!!only && only !== 'xlsx')('xlsx scenario: a formula a pending edit and a collaborator\'s edit both change is saved with its value on every replica', async () => {
    const act = (who: number, a: Record<string, unknown>): Ev => ({ k: 'act', who, a: { fam: 'x', ...a } })
    const up = (who: number): Ev => ({ k: 'deliver', who, dir: 'up' })
    const down = (who: number): Ev => ({ k: 'deliver', who, dir: 'down' })
    const events: Ev[] = [
      // D9 is =B9*C9: both of its cells get a text, by two people at once
      act(1, { fam: 'cell', sheet: 0, r: 8, c: 2, input: 'z' }),
      act(0, { fam: 'cell', sheet: 0, r: 8, c: 1, input: 'green' }),
      up(1),
      down(0),
      act(2, { fam: 'delRows', sheet: 1, at: 6, n: 2 }),
      up(2),
      down(0),
    ]
    const f = await runTrace('xlsx', events, 3)
    expect(f ? formatFailure(f) : null).toBeNull()
  })
})
