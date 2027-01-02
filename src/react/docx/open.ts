import { useRef, useState } from 'react'
import { registerHost } from '../../collab/hosts'
import type { Block, DocxMeta, HFSetResult } from '../../core/docx/types'
import type { DocumentClient } from '../../core/worker/client'
import { useIsoLayoutEffect } from '../common/hooks'
import { DocxEditor, type DocState } from './DocxEditor'
import type { Lines, Sized, ViewSection } from './paginate'
import type { Space } from './render'

/** the blocks of a document and what a view measured of them (`measuredIn`: the section setup each was measured in) */
export interface ViewState extends DocState {
  lines: WeakMap<Block, Lines>
  measuredIn: WeakMap<Block, ViewSection>
  spaced: WeakMap<Block, Space>
  framed: WeakMap<Block, string>
  /** where text goes round floats (see `PageWraps`): each block with nothing beside it, and beside strips, by those */
  plain: WeakMap<Block, Sized>
  banded: WeakMap<Block, Map<string, Sized>>
  beside: WeakSet<Block>
}

/** what the view there is now is told */
export interface DocxWatch {
  /** the pages are about to be laid out anew: what is read stays where it is */
  hold: () => void
  /** more blocks have come */
  read: () => void
  /** an edit was made */
  edited: () => void
  meta: (meta: DocxMeta) => void
  done: (done: { error?: string }) => void
}

type Moves = Pick<DocxMeta, 'moves' | 'moveTexts'>

/**
 * An open document as its view edits it: the blocks read, the editor with its Undo steps, and what was last told of it.
 * It is the client's, not the view's: the file is read once, so a view that comes after another one (which failed as it
 * was drawn, or was taken away) finds here what that one had, and what came in from a room while there was none.
 */
export interface OpenDocx {
  client: DocumentClient
  st: ViewState
  editor: DocxEditor
  meta: DocxMeta | null
  done: { error?: string } | null
  /** the moves the file has, to be reviewed as such */
  moves?: Moves
  /** tells it from the other ones of its client */
  key: number
  /** a view shows it: it is that view's alone (see `useOpenDocx`) */
  held: boolean
  /** it may have missed what was read of the file since (see `close`) */
  behind: boolean
  watch?: DocxWatch
  /** hears what is read of the file, and has it read if nobody had */
  start: () => void
  /** a room's session edits through this editor from now on, once: with a view or without */
  register: () => void
  /** hears nothing more */
  close: () => void
}

/** the document's properties with a change of its headers / footers */
const withHF = (m: DocxMeta, r: Omit<HFSetResult, 'undo'>): DocxMeta => ({
  ...m, header: undefined, footer: undefined, firstHeader: undefined, firstFooter: undefined, parts: undefined, refs: undefined, ...r.headers, titlePg: r.titlePg, sects: r.sects,
})

export function forgetWraps(st: ViewState) {
  st.plain = new WeakMap()
  st.banded = new WeakMap()
  st.beside = new WeakSet()
}

/** nothing of the document is measured: a new view measures it all */
function forgetMeasures(st: ViewState) {
  st.heights = new WeakMap()
  st.lines = new WeakMap()
  st.measuredIn = new WeakMap()
  st.spaced = new WeakMap()
  st.framed = new WeakMap()
  forgetWraps(st)
  st.dirty.clear()
  st.frontier = 0
}

/** whether a document takes tracked changes only */
export const takesTrackedOnly = (client: DocumentClient) => client.info?.protection?.edit === 'trackedChanges' && client.info?.ext !== 'odt'

/** the clients whose file is being read, or was */
const reading = new WeakSet<DocumentClient>()

let made = 0

/** `beside`: the document as another view has it by now, for one more view */
function make(client: DocumentClient, beside?: OpenDocx): OpenDocx {
  const st: ViewState = { blocks: beside ? [...beside.st.blocks] : [], heights: new WeakMap(), lines: new WeakMap(), measuredIn: new WeakMap(), spaced: new WeakMap(), framed: new WeakMap(), plain: new WeakMap(), banded: new WeakMap(), beside: new WeakSet(), dirty: new Set(), frontier: 0 }
  const editor = new DocxEditor(client, st, () => open.watch?.edited())
  // (a document that says so opens with its changes tracked)
  editor.tracksOnly = takesTrackedOnly(client)
  editor.tracking = editor.tracksOnly || !!client.info?.trackRevisions
  if (beside?.editor.styles) editor.styles = beside.editor.styles
  editor.marks = beside?.editor.marks
  editor.looks = beside?.editor.looks
  editor.listPara = beside?.editor.listPara
  if (beside?.moves && beside.done && !beside.done.error) editor.movesRead(beside.moves)
  let offs: (() => void)[] | undefined
  let registered = false
  const open: OpenDocx = {
    client,
    st,
    editor,
    meta: beside?.meta ?? null,
    done: beside?.done ?? null,
    moves: beside?.moves,
    key: ++made,
    held: false,
    behind: false,
    start() {
      if (offs) return
      offs = [
        client.on('docx:blocks', (b) => {
          // (a break says how the blocks before it are to be set)
          if (b.some((x) => x.t === 'sect')) open.watch?.hold()
          for (const x of b) st.blocks.push(x)
          open.watch?.read()
        }),
        client.on('docx:meta', (m) => {
          // a page setup made before the file finished loading (a collaborator's, replayed) wins over the file's
          let next = editor.pageNow ? { ...m, page: editor.pageNow } : m
          if (editor.hfNow) next = withHF(next, editor.hfNow)
          if (editor.sectsNow) next = { ...next, sects: editor.sectsNow }
          tell(next)
          if (m.styles) editor.styles = m.styles
          if (m.marks) editor.marks = m.marks
          if (m.looks) editor.looks = m.looks
          if (m.listPara) editor.listPara = m.listPara
          if (m.final) open.moves = m
        }),
        // (not before the last of the blocks is here: a move is reviewed with both its halves)
        client.on('docx:done', (d) => {
          if (!d.error && open.moves) editor.movesRead(open.moves)
          open.done = d
          open.watch?.done(d)
        }),
      ]
      if (reading.has(client)) return
      reading.add(client)
      client.call('docx.start').catch(() => {})
    },
    register() {
      if (registered || beside) return
      registered = true
      registerHost(client, 'docx', { editor, st })
    },
    close() {
      if (!offs) return
      for (const off of offs) off()
      offs = undefined
      open.behind = !open.done
    },
  }
  const tell = (meta: DocxMeta) => {
    open.meta = meta
    open.watch?.meta(meta)
  }
  editor.onStyles = (styles) => open.meta && tell({ ...open.meta, styles })
  editor.onHeaders = (h) => open.meta && tell({ ...open.meta, ...h })
  editor.onPage = (page, sects) => {
    open.watch?.hold()
    if (open.meta) tell({ ...open.meta, page, sects })
  }
  editor.onHF = (r) => open.meta && tell(withHF(open.meta, r))
  return open
}

/** what the clients' documents are open as */
const opened = new WeakMap<DocumentClient, OpenDocx>()

/**
 * The document of `client` for the view that asks, null until it is given (before anything is painted). It goes from a
 * view to the next one that comes. While a view has it, another view of the same client gets one of its own, as the first
 * has it by then: each is measured and edited by itself, and what is edited in one is not drawn in the other.
 */
export function useOpenDocx(client: DocumentClient): OpenDocx | null {
  const [open, setOpen] = useState<OpenDocx | null>(null)
  const had = useRef<OpenDocx | null>(null)
  useIsoLayoutEffect(() => {
    const first = opened.get(client) ?? make(client)
    opened.set(client, first)
    let mine = had.current
    // (hidden for a while, under `<Suspense>` or `<Activity>`, it goes on with the one it had, zoomed and scrolled as it was)
    if (mine?.client !== client || mine.held || mine.behind) {
      mine = first.held ? make(client, first) : first
      forgetMeasures(mine.st)
    }
    mine.held = true
    if (mine !== first) mine.start()
    had.current = mine
    setOpen(mine)
    return () => {
      mine.held = false
      if (mine !== first) mine.close()
    }
  }, [client])
  // (another client: the view of the one before is taken away first)
  return open?.client === client ? open : null
}
