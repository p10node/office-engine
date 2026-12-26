/**
 * Random edits of random .odt files, saved as .odt (test/odt-fuzz.ts): a seed fixes the document and its edits.
 *
 *   ODT_FUZZ_SEEDS=1000 ODT_FUZZ_FROM=1 bun test test/odt-fuzz.test.ts    more seeds
 *   bun test/odt-fuzz.ts 5000 1                                           many, with a summary
 */
import { afterEach, expect, test } from 'bun:test'
import { closeAll } from './odt-check'
import { run } from './odt-fuzz'

const seeds = Number(process.env.ODT_FUZZ_SEEDS ?? 40)
const from = Number(process.env.ODT_FUZZ_FROM ?? 1)

afterEach(closeAll)

test(`the saved file shows what the editor showed: ${seeds} documents from seed ${from}`, async () => {
  const bad: string[] = []
  for (let seed = from; seed < from + seeds; seed++) {
    const { log, wrong, refused } = await run(seed)
    if (wrong.length || refused) bad.push(`seed ${seed}: ${log.join(' ')}\n  ${[...wrong, refused ?? ''].join('\n  ')}`)
  }
  expect(bad).toEqual([])
}, 1000 * (30 + seeds))
