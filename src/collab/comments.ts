/**
 * Comments in a shared room: setting a comment (adding, editing, resolving, deleting) is one operation, the same for
 * every format. Comments are independent of each other and only change whole, so applying them in hub order is all it
 * takes; the last one sequenced wins. XLSX comments point at a cell, so inserted / deleted rows and columns move them
 * (see `transformX`).
 */
import type { DocComment } from '../core/comments'
import type { DocumentClient } from '../core/worker/client'
import type { ApplyResult } from './session'

export interface CommentOp {
  t: 'comment'
  /** op id (XLSX ops carry one) */
  id?: string
  cid: string
  c: DocComment | null
}

export const isCommentOp = (op: unknown): op is CommentOp => !!op && typeof op === 'object' && (op as { t?: unknown }).t === 'comment'

/** what taking a comment op back puts back: the comment as it was, the replies that went with a thread it deleted; `none`: it changed nothing */
interface CommentUndo {
  cid: string
  prev: DocComment | null
  gone?: DocComment[]
  none?: true
}

const isCommentUndo = (u: unknown): u is CommentUndo => !!u && typeof u === 'object' && 'cid' in u && 'prev' in u

export async function applyComment(client: DocumentClient, op: CommentOp): Promise<ApplyResult> {
  const did = await client.direct('collab.comment', op.cid, op.c)
  // (what nothing came of is not taken back either: setting the comment as it is would mark it changed, here only)
  const undo: CommentUndo = { cid: op.cid, prev: did.prev, ...(did.gone.length ? { gone: did.gone } : {}), ...(did.changed ? {} : { none: true }) }
  return { undo, result: did.prev }
}

/** reverts a comment op (its undo token); false when `undo` is not one */
export function revertComment(client: DocumentClient, undo: unknown): Promise<void> | false {
  if (!isCommentUndo(undo)) return false
  if (undo.none) return Promise.resolve()
  return (async () => {
    await client.direct('comments.set', undo.cid, undo.prev)
    // (after their thread: a reply is kept with it)
    for (const r of undo.gone ?? []) await client.direct('comments.set', r.id, r)
  })()
}
