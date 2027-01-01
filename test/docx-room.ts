/** Two editors without a page in one shared document, for tests of what a command does in a room */
import { afterEach, expect } from 'bun:test'
import type { DocumentClient } from '../src/core/worker/client'
import type { Block } from '../src/core/docx/types'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { bareDocx, type DocxParts } from './docx-builder'
import { load } from './docx-table-harness'

const open: { collab: { close(): void }; client: DocumentClient }[] = []
afterEach(() => open.splice(0).forEach((x) => (x.collab.close(), x.client.destroy())))

/** `shape`: what of a document is compared */
export async function docxRoom(body: string, shape: (blocks: Block[]) => unknown, parts?: DocxParts) {
  const hub = new CollabHub()
  const src = await bareDocx(body, parts)
  const copies: (Awaited<ReturnType<typeof load>> & { collab: ReturnType<typeof startCollab>; line: MemoryTransport })[] = []
  for (const name of ['Ann', 'Bob']) {
    const x = await load(src)
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
    const line = new MemoryTransport(hub, () => 0)
    const c = { ...x, line, collab: startCollab(x.client, { transport: line, room: 'd', user: { name } }) }
    open.push(c)
    copies.push(c)
  }
  const [a, b] = copies
  /** what both copies show, after checking that they are equal and that each saves it */
  const shows = async () => {
    for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
      await new Promise<void>((r) => setImmediate(r))
      if (i > 20 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
    const now = shape(a.blocks)
    expect(shape(b.blocks)).toEqual(now)
    for (const c of copies) {
      const saved = await c.reopen()
      expect(shape(saved.blocks)).toEqual(now)
      saved.close()
    }
    return now
  }
  await shows()
  return { a, b, shows }
}
