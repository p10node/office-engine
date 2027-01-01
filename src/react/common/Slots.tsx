import { createContext, useContext, useEffect, type ReactNode } from 'react'
import { createPortal } from 'react-dom'
import { ToolbarRow } from '../edit/Toolbar'
import type { DocumentClient } from '../../core/worker/client'
import type { Printable } from '../file/print'
import type { ViewController } from '../controller'
import type { Zoom } from './ZoomControl'
import type { Place } from '../docx/place'

/** inserts pictures dropped at a point of the window */
export type DropPictures = (files: File[], at: { x: number; y: number }) => Promise<void>

/** What the active view offers to the File menu. */
export interface FileOps {
  /**
   * Commit and await pending editor work before serializing the document. Rejects on failure.
   * `keepTyped`: what is being typed stays where it is being typed (a save that was asked for before it).
   */
  flush?(keepTyped?: boolean): Promise<void>
  /** all pages, for PDF / print and HTML (a view without it offers neither). `web`: for HTML, where links can be followed */
  printable?(web?: boolean): Promise<Printable>
  /**
   * File → Print and Download as PDF, when their pages are not `printable`'s: the pages for paper, or, asked with
   * `pdf`, the PDF file itself where the view can write it (else the pages are printed). `signal`: the person gave it up
   */
  paper?(pdf: boolean, title: string, signal: AbortSignal): Promise<Printable | Blob>
  /** File → Print, when the view prints otherwise than through `printable` (a PDF file: the file itself) */
  print?(): Promise<void>
  /** text formats: 'txt' / 'md' / 'html' (documents; 'txt' for presentations), 'csv' / 'tsv' (current sheet; a Blob, as a sheet can be large). `base`: the Markdown / HTML source the document was opened from, which what was not edited is kept from */
  text(format: string, base?: string): Promise<string | Blob>
  /** File → Document details: [label, value] rows */
  stats(): [string, string][]
  /** File → Import (spreadsheets): the rows of a delimited text file (CSV / TSV) into a new sheet */
  importText?(file: Blob, name: string): Promise<void>
}

export interface ViewerApi {
  /** editor bar mount point (null when the viewer toolbar is hidden) */
  bar: HTMLElement | null
  editable: boolean
  /** report unsaved changes */
  setDirty: (dirty: boolean) => void
  /** build + hand off the edited file */
  save: () => Promise<void>
  /** whether files may be downloaded to the user's device */
  canDownload: boolean
  client: DocumentClient | null
  /** set by the mounted view (see useFileOps) */
  fileOps: { current: FileOps | null }
  /** set by the mounted view (see useSelectAll): Ctrl/⌘+A. `fromPage`: the key was pressed outside the viewer, which keeps its focus */
  selectAll: { current: ((fromPage: boolean) => void) | null }
  /** set by a view with a Find bar that leaves the key to the viewer (see useFind): Ctrl/⌘+F */
  find: { current: (() => void) | null }
  /** the viewer's controller: the view publishes its state and registers its commands there */
  ctl: ViewController | null
  /** the host draws the controls: the view shows no zoom, outline, sheet tabs or slide list of its own */
  headless: boolean
  /** the currency the host names for amounts (ISO 4217); absent: dollars */
  currency?: string
  /** addresses typed in a document become links, paragraphs begun with `1. ` or `- ` items of a list; its quotes, dashes and signs those of typography (`DocViewerProps.autoFormat`) */
  autoLinks: boolean
  autoLists: boolean
  typography: boolean
  /** report that something is being typed which is not yet in the document, and would be lost with it */
  setTyping: (typing: boolean) => void
  /** set by a view while what it shows has no text to download (a chart sheet) */
  setNoText: (on: boolean) => void
  /** set by a view that takes dropped pictures (see useDropPictures) */
  pictures: { current: DropPictures | null }
  /** the view is of the document built again from its edited source: it takes over from the one before it */
  rebuilt: boolean
  /** what that one left for it (see `KeptView`) */
  kept: { current: KeptView }
}

/**
 * What a view leaves, as it goes, for the view of the same document built again from its source: to the person it is
 * the same document. A new view takes it in a layout effect (the old one has left it by then, not yet as it renders).
 */
export interface KeptView {
  /** the keyboard was in the view; `typing`: in the field of its Find bar, with the caret there */
  focused?: boolean
  typing?: [number, number]
  /** of a document: where it was read, how large, and what was open beside it */
  docx?: { zoom: Zoom; outline: boolean; find: { open: boolean; q: string; idx: number }; place?: Place }
}

export const ViewerContext = createContext<ViewerApi>({
  bar: null,
  editable: false,
  setDirty: () => {},
  save: async () => {},
  canDownload: true,
  client: null,
  fileOps: { current: null },
  selectAll: { current: null },
  find: { current: null },
  ctl: null,
  headless: false,
  autoLinks: true,
  autoLists: true,
  typography: false,
  setTyping: () => {},
  setNoText: () => {},
  pictures: { current: null },
  rebuilt: false,
  kept: { current: {} },
})

export const useViewer = () => useContext(ViewerContext)

/** Publishes the view's file operations (latest closure each render) to the File menu. */
export function useFileOps(ops: FileOps) {
  const slot = useViewer().fileOps
  useEffect(() => {
    slot.current = ops
  })
  useEffect(
    () => () => {
      slot.current = null
    },
    [slot],
  )
}

/** Publishes the view's select-all: Ctrl/⌘+A from the viewer chrome or, with `captureSelectAll`, from anywhere on the page. */
export function useSelectAll(fn: (fromPage: boolean) => void) {
  const slot = useViewer().selectAll
  useEffect(() => {
    slot.current = fn
  })
  useEffect(
    () => () => {
      slot.current = null
    },
    [slot],
  )
}

/** Publishes how the view opens its Find bar: Ctrl/⌘+F from anywhere in the viewer. */
export function useFind(fn: () => void) {
  const slot = useViewer().find
  useEffect(() => {
    slot.current = fn
  })
  useEffect(
    () => () => {
      slot.current = null
    },
    [slot],
  )
}

/** Publishes how the view takes pictures dropped on it; undefined while it takes none. */
export function useDropPictures(fn: DropPictures | undefined) {
  const slot = useViewer().pictures
  useEffect(() => {
    slot.current = fn ?? null
  })
  useEffect(
    () => () => {
      slot.current = null
    },
    [slot],
  )
}

/** Renders the editor bar into the viewer's toolbar row. */
export function EditorBar({ children }: { children: ReactNode }) {
  const { bar } = useViewer()
  return bar ? createPortal(<ToolbarRow>{children}</ToolbarRow>, bar) : null
}
