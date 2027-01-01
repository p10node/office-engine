# API

## React

```tsx
import { DocViewer } from '@p10node/office-engine'

const fileTexts = { file: { menu: 'Files' } }

<DocViewer src={file} style={{ height: 600 }} />                 // File | Blob | ArrayBuffer | Uint8Array
<DocViewer src="https://cdn.example.com/report.xlsx" />          // URL → Range requests
<DocViewer src={url} headers={{ Authorization: `Bearer ${t}` }} credentials="include" />
<DocViewer src={file} editable onSave={(blob, name) => upload(blob, name)} />  // editing
<DocViewer src={file} allowSave={false} allowDownload={false} />  // no Save/Download, no image download
<DocViewer src={file} fileMenu={false} />                         // no File menu
<DocViewer src={file} theme="dark" />                             // dark chrome; "auto" follows the OS setting
<DocViewer src={file} editable locale="de-DE" />                  // numbers typed as 1,5 and 1.234,5
<DocViewer src={file} fonts={[{ family: 'Carlito', src: '/fonts/Carlito-Regular.ttf' }]} />  // font files, see Fonts
<DocViewer src={file} strings={fileTexts} />                       // override individual UI texts
```

### File menu

| Item                      | DOCX                       | XLSX                           | PPTX                       |
|---------------------------|----------------------------|--------------------------------|----------------------------|
| New                       | blank document             | blank spreadsheet              | blank presentation         |
| Open… (`Ctrl+O`)          | any supported file         | any supported file             | any supported file         |
| Import CSV into new sheet | –                          | `.csv` / `.tsv`                | –                          |
| Save (`Ctrl+S`)           | ✓                          | ✓                              | ✓                          |
| Rename…                   | ✓                          | ✓                              | ✓                          |
| Download as (native)      | `.docx`                    | `.xlsx`                        | `.pptx`                    |
| PDF                       | pages as shown             | current sheet, by page set-up                          | one slide per page         |
| Web page                  | `.html`, images inlined    | `.html` (current sheet)        | `.html`, images inlined    |
| Text                      | `.txt`, `.md`              | `.csv`, `.tsv` (current sheet) | `.txt` (incl. notes)       |
| Document details          | pages, words, characters   | sheets, used range             | slides, slide size         |
| Print (`Ctrl+P`)          | ✓                          | ✓                              | ✓                          |
| Host items                | `fileMenuItems`            | `fileMenuItems`                | `fileMenuItems`            |
| About Office Engine       | ✓ (`about`)                | ✓ (`about`)                    | ✓ (`about`)                |
| Close                     | `onClose`                  | `onClose`                      | `onClose`                  |

Open converts other formats: `.csv` / `.tsv` → workbook, `.txt` / `.md` / `.html` → document (headings, lists, bold / italic, links), `.mmd` / `.puml` / `.dot` / `.gv` → document with the drawing. Converted files start unsaved; Save writes the Office file.
New / Open replace the shown document until the host passes another `src` (unsaved changes are confirmed first; both are hidden during collaboration).
Rename changes the shown name and the name used by Save / Download (`onRename` receives it); it does not reload the document.
Document details also lists the file's core properties (title, author, created, modified…).
PDF goes through the browser print dialog ("Save as PDF"), so text stays selectable.
A workbook's Print and PDF are the current sheet on the pages its page set-up gives, its numbers and dates written as the viewer's locale shows them, laid out by the library (see [PDF output](#pdf-output), "Sheets"). Its PDF is downloaded as a `.pdf` file written by the library itself, without the dialog, when font files declared in [`fonts`](#fonts) serve all the text of those pages: declare the files for the families the documents use (or their fallbacks: Carlito for Calibri), with their bold and italic. If some text has no file (or a file may not be embedded, or the text needs a shaping engine, as Hebrew, Arabic, Indic scripts and decomposed accents do), the same pages go to the print dialog, the text drawn by the browser. Text without a file is measured on an `OffscreenCanvas` in the worker; a browser without one there gets it set in Helvetica or Arial, with estimated widths. The print dialog is given 1,000 pages at most, and about half a million filled cells; [a sheet on paper](features.md#file-menu) says which sheet sizes reach that.
`allowDownload={false}` also hides Download as / Print and blocks `Ctrl+P`.
A PDF file has a shorter menu: Download as gives the file itself and its plain text, Document details its title, author, pages, page size and producer, and Print prints the file (see [PDF files](#pdf-files)).
About Office Engine says what the viewer is: the library's version, its license, its website and source, and a link that reports a problem. The link opens a new issue of the library on GitHub, its text started with the version, the browser and the kind of file that is open (`doc, shown as docx`); nothing of the document is in it, not its name either. It is offered with or without a document, so also for a file that did not open. A host that says what it is itself turns it off with `about={false}` and may add an entry of its own to `fileMenuItems`; the library's version is the export `VERSION` (`OfficeEngine.VERSION` in the script build). A build of a release names the release (`0.25.0`); any other build, as the playground of the main branch, names its commit (`0.0.0-dev+1a2b3c4`).

```tsx
<DocViewer
  src={file}
  fileMenuItems={[{ label: 'Share…', icon: 'open', onClick: share }, { label: 'Version history', onClick: history }]}
  onRename={(name) => api.rename(id, name)}
  onClose={() => router.back()}
/>
```

CSS is auto-injected, no import needed (or import `@p10node/office-engine/styles.css` with `injectStyles={false}`). Container must have a height. Colors, type and shape: [Theming](theming.md).

| Prop               | Type                                                         | Default   | Notes                                                                                                                                                        |
|--------------------|--------------------------------------------------------------|-----------|--------------------------------------------------------------------------------------------------------------------------------------------------------------|
| `src`              | `File \| Blob \| ArrayBuffer \| Uint8Array \| string \| URL` | –         | Office (also 97-2003); OpenDocument; RTF; Pages/Keynote/Numbers; Visio; e-mail; CSV/TSV, text, code, Markdown, HTML, diagrams; PDF (with `pdfjs`)            |
| `name`             | `string`                                                     | auto      | Display name; its extension also tells the format of a `Blob` / `ArrayBuffer`                                                                                |
| `language`         | `string`                                                     | –         | Source code in this language (`'typescript'`, `'ts'`, `'python'`, `'c++'`…): the code view, whatever the name says                                           |
| `toolbar`          | `boolean`                                                    | `true`    | Top bar (name, status, progress)                                                                                                                             |
| `toolbarExtra`     | `ReactNode`                                                  | –         | Extra buttons on the right of the toolbar                                                                                                                    |
| `zoom`             | `number \| 'fit'`                                            | `'fit'`   | Initial zoom (docx/pptx/pdf; a sheet opens at the zoom it was saved with)                                                                                                                                 |
| `thumbnails`       | `boolean`                                                    | `true`    | Thumbnail column for pptx                                                                                                                                    |
| `headers`          | `Record<string,string>`                                      | –         | Headers for URL requests                                                                                                                                     |
| `credentials`      | `RequestCredentials`                                         | –         | Cross-origin cookies                                                                                                                                         |
| `worker`           | `() => Worker \| false`                                      | inline    | Custom worker (CSP), `false` = main thread                                                                                                                   |
| `styleTarget`      | `Document \| ShadowRoot`                                     | document  | Where CSS is injected                                                                                                                                        |
| `injectStyles`     | `boolean`                                                    | `true`    | Inject the stylesheet; false when the page loads `@p10node/office-engine/styles.css` itself                                                                  |
| `theme`            | `'light' \| 'dark' \| 'auto' \| ThemeOptions`                | `'light'` | Color scheme of the chrome; `'auto'` follows `prefers-color-scheme`; an object adds token overrides ([Theming](theming.md)). Documents keep their own colors |
| `locale`           | `string`                                                     | inherited | BCP 47 tag for number/date display and numeric input. See [UI texts](#ui-texts) and [input](#numbers-typed-in-a-locale)                                      |
| `currency`         | `string`                                                     | –         | ISO 4217 code (`EUR`) the sheet toolbar's currency button formats with, written as `locale` writes it; dollars without one                                   |
| `dateOrder`        | `'dmy' \| 'mdy'`                                             | –         | CSV / TSV: day or month first, where the file does not say it. See [dates of a text file](#dates-of-a-text-file)                                              |
| `strings`          | `StringsOverride`                                            | –         | Texts merged over the enclosing provider or English, key by key; may include a formatting `locale`                                                           |
| `editable`         | `boolean`                                                    | `false`   | Open in edit mode (Pages, Keynote, Numbers, Visio files and e-mail stay view only)                                                                            |
| `allowEdit`        | `boolean`                                                    | `true`    | Show Edit/View button                                                                                                                                        |
| `allowSave`        | `boolean`                                                    | `true`    | Show Save/Download button, enable Ctrl+S                                                                                                                     |
| `allowDownload`    | `boolean`                                                    | `true`    | Allow downloads to device (save without `onSave`, images)                                                                                                    |
| `fileMenu`         | `boolean`                                                    | `true`    | File menu: open, download as PDF / HTML / text, print                                                                                                        |
| `allowOpen`        | `boolean`                                                    | `true`    | File → New / Open (off during collaboration)                                                                                                                 |
| `newFile`          | `{ paper?, language?, author? }`                             | –         | What File → New makes: `'a4'` or `'letter'`, the BCP 47 tag of the text (both: from `locale`, else the browser's language), who made it (else the user of `comments` or `collab`) |
| `nativeOdf`        | `boolean`                                                    | `false`   | Save an `.odt` as `.odt` (off: as `.docx`); read when a file opens, no effect with `collab`. See [OpenDocument](features.md#opendocument-text-saved-as-odt)  |
| `autoFormat`       | `{ links?, lists?, typography? } \| false`                   | links, lists | What a document changes as it is typed: addresses to links (`links`, on), `1. ` and `- ` to lists (`lists`, on), quotes, dashes and signs (`typography`, off). See [Editing](features.md#docx)       |
| `captureSelectAll` | `boolean`                                                    | `true`    | Ctrl/⌘+A from anywhere on the page selects the document; `false`: from the viewer only                                                                       |
| `fileMenuItems`    | `FileMenuItem[]`                                             | –         | Extra File menu entries (`label`, `onClick`, `icon`, `hint`)                                                                                                 |
| `about`            | `boolean`                                                    | `true`    | File → About Office Engine: the library's version, license, links, and where a problem is reported; see [File menu](#file-menu)                              |
| `icons`            | `Icons`                                                      | built-in  | Your own icons: a map by `IconName` or a resolver `(name, { size }) => node`; see [Icons](#icons)                                                            |
| `components`       | `Partial<UIComponents>`                                      | built-in  | Replacements for toolbar and dialog controls. See [Theming](theming.md#your-own-components).                                                                 |
| `fonts`            | `FontSource[]`                                               | –         | Font files for the documents' text (the library ships none), loaded when a document uses them; see [Fonts](#fonts)                                           |
| `pdfjs`            | `PdfJsSource`                                                | –         | pdf.js, to show PDF files: a module URL, an `import()` function or the module; loaded when a PDF opens. See [PDF files](#pdf-files)                          |
| `onRename`         | `(name) => void`                                             | –         | File → Rename result, the name `onSave` will receive: extension included (a text file keeps its own, `.markdown`, `.htm`, `.svgz`…)                          |
| `onClose`          | `() => void`                                                 | –         | Adds File → Close                                                                                                                                            |
| `onSave`           | `(blob, name) => void`                                       | download  | Receives saved file (downloads by default): the Office file, or a Markdown / HTML / SVG / source file (an `.odt` with `nativeOdf`) as itself, `blob.type` naming its `charset`; `name` keeps the extension of the opened file (`.markdown`, `.htm`), and a gzip-compressed one (`.svgz`, `.md.gz`) arrives compressed, its `type` `image/svg+xml` or `application/gzip`                |
| `onDirtyChange`    | `(dirty) => void`                                            | –         | Whether there are unsaved changes; `true` once more after a save during which the document was edited, so a host may save each time it is told `true` |
| `warnBeforeLeaving` | `boolean`                                                   | `true`    | The browser asks before the page is left while work would be lost (see [Unsaved work](#unsaved-work))                                                        |
| `collab`           | `CollabOptions`                                              | –         | Real-time collaboration, see [collaboration](collaboration.md)                                                                                               |
| `comments`         | `CommentOptions \| false`                                    | `{}`      | Comments (see below); `false` hides them                                                                                                                     |
| `onLoad`           | `(client) => void`                                           | –         | Once per opened document                                                                                                                                     |
| `onError`          | `(error) => void`                                            | –         | A file that did not open or was not saved, and [a fault while the viewer is drawn](#when-the-viewer-fails). A protected file whose password was not given: `error.code` is `'password-required'` (see [Password-protected files](#password-protected-files)) |
| `controller`       | `ViewerController`                                           | its own   | The viewer's state and commands for the host, see [headless mode](#headless-mode)                                                                            |
| `headless`         | `boolean`                                                    | `false`   | The document alone: no top bar, zoom control, outline panel, sheet tabs or slide list                                                                        |

### What a saved file says of itself

A DOCX, XLSX or PPTX file (also one converted to them) that the viewer saves with a change says so in `docProps/core.xml`: `modified` is the time of the save and `revision`, where the file has one, is one more than in the file opened. `lastModifiedBy` is `comments.user.name`, else `collab.user.name`, else `user` of `<office-viewer>`. When you give none, it is **taken out**: the name in the file is of whoever changed it before, not of this change. The author (`creator`) stays. A save with no edit since the last one gives the same time again. The counts of pages, words or slides in `docProps/app.xml` are taken out, as they are those of before the change (Office writes them again). A file without `core.xml` gets one.

A save that changes nothing writes no date and no name: it has the same parts as the file opened, with the same content, and, with a mark, the same dates of its entries. The archive itself is written anew, so its bytes may differ from those of a file another program wrote. The change is seen in the file, not in the history: after Undo back to the file there is none. A CSV or TSV file saved as a workbook has its rows written by the save, so it says it was changed then.

Without a viewer nothing is written unless you ask: `doc.call('save', undefined, { time: new Date(), by: 'Ann' })`. The library reads no clock and no user name of its own, so `save` without it gives the same parts whenever it is called (snapshots of rooms do). An `.odt` saved as `.odt`, a Markdown, HTML or source file get no date.

### Unsaved work

The viewer does not let work that is stored nowhere else go without the user or your code saying so: edits not yet saved (also a cell still being typed), and in a shared document the operations the room has not acknowledged (what the room has is stored, whether or not it was saved as a file).

- **Props**: an open document is read again only for another `src` or `password`; that drops its edits, without a question, so change them only when you mean it (`onDirtyChange` tells you). `name` is its label: title, saved name and details follow it. `headers`, `credentials` and `worker` are taken as they are when the next document is opened (an inline `worker` function is fine). A document that failed to open is opened again when `name`, `headers`, `credentials` or `language` change, and one still opening when `name` gets another extension. `language` colors and names an open source file at once; a text file that would now open as another kind of document (another `language`, or a `name` with another extension) is read again only if it was never edited.
- **Unsaved** means edited since what was last stored: every edit counts, one that puts a thing back as it was too; a preview built from an edited source is no edit. Turning editing off writes what was being typed (a cell, a slide’s text, the header and footer dialog; a value a cell refuses is dropped, and said).
- **A shared document** keeps what the room has not acknowledged on the device, so a reload does not lose it (`collab.keepUnsent`, on by default: [what is stored](collaboration.md#changes-kept-on-the-device)). It is written **unencrypted** and is **not cleared at sign-out**: `keepUnsent: false` turns it off. What could not be put back is `collab.unsent()`, removed by `collab.discardUnsent(id)`; `collab.retryUnsent(id)` tries again what was too large to reach the server.
- **Leaving the page**: while there is such work (and the document can be saved), a `beforeunload` listener makes the browser ask. There is none otherwise, so the page keeps its place in the back / forward cache. `warnBeforeLeaving={false}` for a host that asks itself. The viewer does not ask when your code unmounts it, changes `src` or handles `onClose`.
- **Files dragged onto the viewer** never replace the page. A picture dropped on the pages of a document or on a slide being edited is inserted there (a spreadsheet says, over its grid, that it cannot hold one); elsewhere, and under a dialog, nothing is inserted. Another file is opened as by File → Open, with its question, where the viewer offers that command (`toolbar`, `fileMenu`, `allowOpen`, `allowEdit`, no `collab`); of several files the first. To handle a drop yourself, call `preventDefault()` in your `dragover` and `drop` handlers, on an element around the viewer: it then does nothing. Text and HTML dragged are the editor's, as before.
- **`controller.save()`** (and the `save()` of your own buttons) resolves once the work held at the call is stored: `onSave` resolved, or the download started. It rejects when it was not: `onSave` rejected or threw, the file could not be built, the document was closed or replaced before the file was handed over (one already handed to `onSave` settles as `onSave` does), or saving is not allowed (`allowSave={false}`, or no download and no `onSave`) while there are unsaved changes. The `error` event and the message in the viewer stay. A call while a save runs waits for it; edits made since that save read the document are saved by one more call of `onSave`, shared by all who waited. What is being typed when you call is written and is part of it; what is typed later is not, and stays where it is typed. (A value its cell refuses, by data validation, is not written: the viewer says so, and the save goes on without it.) With nothing unsaved it saves the document as it is; with no document open, or saving not allowed and nothing unsaved, it resolves and does nothing. Catch the rejection: `ctl.save().catch(…)`. The viewer's own button and shortcuts do. **`onSave` must not wait for `save()`**: the viewer cannot tell that call from another one, it waits for the save that is waiting for `onSave`, and neither ever settles.

### When the viewer fails

When something throws while the viewer is drawn (a fault of the library, an icon or a control of yours that throws), it stays in the viewer: your page is not taken away with it, as React does without an error boundary.

- `onError` is called (`<office-viewer>` fires `error`) with what was thrown.
- A view that cannot be drawn says so in its place, and offers to show the document again and to download it (not with `allowDownload={false}`). The document stays open with the edits made so far and their Undo steps, in a shared document with those of the others too. What was still being typed in a cell, or composed by an input method, is not kept. It is drawn again by itself when editing is turned on or off, or another file is opened.
- A download from there is the Office document. *Save* of a Markdown or HTML file that was edited as a document fails until the view is back: its text is built from what the view has.
- The bar, the comments, a dialog or the source beside the document fail alone: that part is gone or closed, the document stays.
- What `toolbarExtra` throws is caught last, by a boundary around the whole viewer, which then opens the file anew. Put one of your own around it if it may fail.

`DocxView`, `XlsxView`, `PptxView` and `PdfView` used on their own have no such boundary: put them in one of yours.

### Headless mode

For a host that draws its own controls around the document: `headless` leaves the viewer with the document alone, and a
`controller` (`createViewerController()`) carries its state and the commands that drive it. While editing, the formatting
toolbar keeps its row above the document; dialogs, the find bar and the comments panel are the viewer's own. `toolbar`
set explicitly brings back the top bar (File menu, comments, Save) and leaves the rest headless.

```tsx
import { createViewerController, DocViewer, useViewerState } from '@p10node/office-engine'
import { useMemo } from 'react'

function Viewer({ file }: { file: File }) {
  const ctl = useMemo(() => createViewerController(), [])
  const s = useViewerState(ctl)
  return (
    <>
      <nav>
        {s.outline?.items.map((i) => (
          <button key={i.id} aria-current={i.current} style={{ paddingLeft: i.level * 12 }} onMouseDown={(e) => e.preventDefault()} onClick={() => ctl.goto(i.id)}>
            {i.title}
          </button>
        ))}
      </nav>
      {s.zoom && <button onClick={() => ctl.zoomIn()}>{s.zoom.value === 'fit' ? 'Fit' : `${Math.round(s.zoom.effective * 100)}%`}</button>}
      {s.canEdit && <button onClick={() => ctl.setEditing(!s.editing)}>{s.editing ? 'View' : 'Edit'}</button>}
      {s.dirty && <button onClick={() => ctl.save().catch(() => {})}>Save</button>}
      <DocViewer src={file} controller={ctl} headless style={{ height: 600 }} />
    </>
  )
}
```

| `ViewerState`        | Meaning                                                                                                                                                                                                           |
|----------------------|-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
| `rev`                | counts the changes (the state object is replaced on each)                                                                                                                                                         |
| `kind`               | `'docx'`, `'xlsx'`, `'pptx'`, `'pdf'`, or `null` before a document is open                                                                                                                                        |
| `loading`            | loading or downloading                                                                                                                                                                                            |
| `editing`, `canEdit` | in edit mode; whether editing is possible (allowed, not view only)                                                                                                                                                |
| `dirty`, `saving`    | unsaved changes; a save running                                                                                                                                                                                   |
| `canUndo`, `canRedo` | whether undo / redo can run (spreadsheets and presentations count the edits made here; in a text of a slide both are offered while it is edited)                                                                  |
| `zoom`               | `{ value: 'fit' \| number, effective }`; in a spreadsheet that of the shown sheet (`setZoom('fit')` sets 100 %)                                                                                                                                                  |
| `page`               | `{ current, count }` from 1: the page (documents; `count` 0 while laid out) or slide in view, at the end of a document its last page; `null` for spreadsheets                                                     |
| `outline`            | `{ kind, items: [{ id, title, level, current }] }`: a document's headings, a workbook's visible sheets, a presentation's slides (titled by their title placeholder, else "Slide n"), a PDF file's bookmarks       |
| `status`             | the status line ("Page 2 of 7 · 1,204 words", with a selection "… · 3 of 1,204 words", "Slide 3 of 12", "200 rows × 8 cols")                                                                                                                               |
| `format`             | while editing, the formatting at the selection (`TextFormat`, below), retained while using focused host controls; `null` without a valid target, while viewing, and in a presentation unless text is being edited |

Commands: `setEditing(on)`, `save()`, `undo()`, `redo()`, `zoomIn()`, `zoomOut()`, `setZoom('fit' | number)`,
`goto(outlineId)`, `gotoPage(n)`, `present()` (a slideshow from the slide in view), `print()`, `fileAction(id)` (a File menu
action: `pdf`, `html`, `text:md`, `details`, `rename`, `about`…), `toggleComments(open?)`, `format(command)` (below). A command the
open document has no use for does nothing. For an open Markdown or HTML file, `text:md` or `html` (its own format) downloads
the file that `save()` writes, without saving it. `subscribe(fn)` returns its unsubscribe; `snapshot()` the current state;
`useViewerState(ctl)` is the state in React. Without `react`, `mount()` returns the controller (`mounted.controller`), and
`<office-viewer headless>` has it as `element.controller`. Keep a subscription active to receive the complete DOCX
headings and PPTX slide titles.

#### Formatting

One formatting API for documents, cells and slide text, for a toolbar of your own:

```tsx
const f = useViewerState(ctl).format
<button aria-pressed={!!f?.bold} disabled={!f} onMouseDown={(e) => e.preventDefault()}
  onClick={() => ctl.format({ op: 'toggle', mark: 'bold' })}>B</button>
```

`TextFormat`: `bold`, `italic`, `underline`, `strike`, `font`, `size` (points), `color`, `highlight` (a cell's fill in a
spreadsheet), `align` (`'left' | 'center' | 'right' | 'justify' | 'distribute'`; `'distribute'` is Word's scattered text,
its last line stretched too, and documents only), `list` (`'bullet' | 'number' | null`; undefined for
cells). In documents and slides the four marks are `true` when all of the selected text has them, and `toggle` turns a mark on for the
whole selection unless all of it has it; in cells the active cell decides both. `FormatCommand`: `{ op: 'toggle', mark }`, `{ op: 'font', name }`, `{ op: 'size', pt }`, `{ op: 'color', color }`,
`{ op: 'highlight', color }` (`null` removes either), `{ op: 'align', align }`, `{ op: 'list', list }`, `{ op: 'clear' }`.
Sizes must be finite and in **1–400 points**, rounded to the nearest half point, just like the built-in size box.
Invalid sizes do nothing before mutation, dirty state or history. Font names are trimmed and must be nonempty without control characters.

Color commands accept opaque **`#rgb`, `#rrggbb`, or `#rrggbbff`** (normalized to six hex digits); `null` removes the color.
Other CSS syntax, including names (`red`), functions (`rgb(...)`), and translucent colors, is rejected before mutation.
The snapshot may still contain other CSS colors read from the original file.

`list` commands **set every selected paragraph** to `'bullet'` or `'number'`, including mixed selections; `list: null`
explicitly removes lists (a paragraph of a Word document's style *List Paragraph* gets the default style with it, as from
the button). Repeating a setter is idempotent. The built-in toolbar buttons still toggle.
The snapshot reports the first selected paragraph's list, without aggregating mixed selections: `list: null` means no list;
`list: undefined` means lists are unsupported (cells). Other optional `TextFormat` fields may be undefined when unspecified
or unsupported; `format: null` means there is no formatting target. Unknown operations and invalid arguments do nothing.

Each mutating format command is a separate undo step (caret-only pending marks follow normal typing behavior). For a live
font/size field, keep a local draft and commit on blur or Enter when one undo step per finished value is desired; do not
publish every prefix of a font name. The controller also supports live commands while preserving native input focus.

Cells support marks, font, size, text color, fill, left/center/right alignment and clear; lists and justified alignment do
nothing. DOCX and PPTX support every command above. Tables, pictures, tracked changes and cell borders stay with the built-in
toolbars.

Focused host buttons, menu items, inputs, textareas and selects keep the logical editor target. Formatting preserves
the host control's focus, including keyboard activation and live `onChange` commands. Prevent mouse down on nonfocusable
menu options to avoid moving focus to the page background and losing the target; buttons may also prevent mouse down
to keep focus in the document. Native text fields retain their own text selection. A true selection loss, leaving edit mode, ending slide text editing, or replacing the source clears
the target. For example, a host size input can use `disabled={!f}` and send a size on change:

```tsx
<input aria-label="Font size" type="number" disabled={!f} defaultValue={f?.size}
  onChange={(e) => ctl.format({ op: 'size', pt: e.currentTarget.valueAsNumber })} />
```

Controller actions obey `allowSave`, `allowDownload` and `allowOpen` even when the File menu is hidden.
`fileMenu={false}` hides the menu and disables its Open and Print shortcuts. Ctrl/⌘+S and host controller commands remain available, subject to their own permissions.
`allowEdit` controls the Edit/View toggle and CSV import; `editable` and `setEditing()` control edit mode, including when the toggle is hidden.
A Word document protected for comments only is never `editing` nor `canEdit`; `editable` and `setEditing(true)` then allow comments (as `comments.canComment` does).
Prevent the default mouse-down action on host outline buttons (as above) to preserve the editor focus and an open XLSX formula while switching sheets.
New/Open replace the document and remain available for a read-only file when `allowOpen` permits them.
Import requires `allowEdit` and an editable workbook; it remains available with `allowOpen={false}`. Controllers are created with
`createViewerController()`; publishing and attachment methods are internal to the engine.

Use one controller per mounted viewer. Give a modal or fullscreen viewer its own controller, even when it shows the same file.
During a temporary overlap, the latest mounted viewer owns a shared controller. Releasing it clears the controller;
an older viewer that remains mounted does not automatically regain ownership.

#### Ready-made controls

For a host that wants the controls but its own layout, each of these is driven by the controller alone and placed
anywhere around a headless viewer:

```tsx
import { DocViewer, FormatBar, OfficeUIProvider, OutlineList, SheetTabs, StatusText, useThemeRoot, ZoomBar } from '@p10node/office-engine'
import { de } from '@p10node/office-engine/locales/de'

const root = useThemeRoot(theme, undefined, { host: true })
<OfficeUIProvider icons={icons} components={components} strings={de}>
  <header className={root.className} style={root.style}>
    <ZoomBar controller={ctl} /> <StatusText controller={ctl} />
    <FormatBar controller={ctl} />
  </header>
  <aside className={root.className} style={root.style}><OutlineList controller={ctl} /><SheetTabs controller={ctl} /></aside>
  <DocViewer src={file} controller={ctl} headless theme={theme} />
</OfficeUIProvider>
```

| Control | Shows |
|---|---|
| `ZoomBar` | zoom out, the zoom (a click switches between fitting the width and 100 %; in a spreadsheet it sets 100 %), zoom in |
| `StatusText` | the status line |
| `OutlineList` | headings (indented), sheets or slides; a click shows it, the one in view is marked |
| `SheetTabs` | a workbook's sheets as tabs; nothing for other documents |
| `FormatBar` | while editing: undo, redo, size, bold / italic / underline / strike, alignment, lists (where there are lists), clear formatting |

They render through the same components, icons, texts and design tokens as the built-in toolbars: outside `DocViewer`,
`OfficeUIProvider` supplies the components, icons and strings to both the controls and the viewer. An element with `useThemeRoot()`'s class and style supplies the tokens. Give a
container of controls `{ host: true }`: it is sized by them, and their popups (the size list, the overflow menu) show
beyond it, above the viewer.

### Comments

```tsx
<DocViewer
  src={file}
  editable
  comments={{
    user: { id: me.id, name: me.name },                              // author of the comments written here
    mentions: (q) => api.members(nodeId, q),                         // or a list: [{ id, name }, …]
    onEvent: (e) => e.mentioned.length && api.notify(e.mentioned, e), // notify people mentioned
    open: true,                                                      // panel open on load
  }}
/>
```

| `CommentOptions` | Type                                                      | Default                      |
|------------------|-----------------------------------------------------------|------------------------------|
| `user`           | `{ name, id?, initials? }`                                | the `collab` user, else "Me" |
| `mentions`       | `CommentUser[] \| (query) => CommentUser[] \| Promise<…>` | none (no `@` suggestions)    |
| `canComment`     | `boolean`                                                 | while editing                |
| `onEvent`        | `(e: CommentEvent) => void`                               | –                            |
| `open`           | `boolean`                                                 | `false`                      |
| `focus`          | `string` (a comment id)                                   | –                            |

The name of `user` (else of `collab.user`) is also written into every Office file saved with a change, as [who changed it last](#what-a-saved-file-says-of-itself); it stays out only when you give no name (comments are then by "Me", and `<office-viewer>` without `user` writes none), and a room's `collab.user` always has one.

Comments are offered where the open file can hold them. Pictures, PDF files, source files, Markdown and HTML files have none.

`focus` shows a thread when the document opens (a link from a notification): the panel opens on it and the document scrolls to its place.

`onEvent` is called for the changes made in this viewer (not for collaborators' — each of them reports their own). It is not called for what Undo and Redo do to comments (in a workbook they take back and make again comments as they do edits of cells): a host that keeps its own copy of the comments follows the document's `comment` event, or `comments.list`.

| `CommentEvent` | Meaning                                                                                     |
|----------------|---------------------------------------------------------------------------------------------|
| `type`         | `'add'`, `'reply'`, `'edit'`, `'delete'`, `'resolve'`, `'reopen'`                           |
| `comment`      | the comment (`DocComment`: `id`, `parent?`, `author`, `time`, `text`, `mentions?`, `done?`, `zone?`) |
| `thread`       | the thread's first comment                                                                  |
| `mentioned`    | people mentioned by this change: all of a new comment's, those an edit added                |
| `participants` | the people who wrote the thread's other comments (not the one who made the change)          |
| `quote`        | what the thread points at: the commented text, `Sheet1!B3`, `Slide 2`                       |

`time` is ISO 8601, in UTC. In a DOCX file from an older version of Word it has no zone (`2026-12-24T09:15:00`): the file says only what the clock of the comment's author said (`new Date(time)` takes it as local time, as Word does). A comment a host writes itself (`comments.set`) may have a time with an offset, or `zone` (minutes ahead of UTC): the file then also has the time of that clock, which older versions of Word show.

A comment's author and mentions carry the `id` the host gave (stored in the file's people / persons / authors list), so a host can tell its users apart after the file was saved and reopened. Ownership (edit / delete) is by `user.id` when there is one, else by name.

Use individual views / build your own UI:

```tsx
import { useDocument, useThemeRoot, DocxView, XlsxView, PptxView } from '@p10node/office-engine'
import '@p10node/office-engine/styles.css' // or call injectStyles() once: only DocViewer loads the stylesheet by itself

const { client, error, progress } = useDocument(src) // read again for another `src` or `password` only
const root = useThemeRoot()
if (client?.kind === 'xlsx') return <div className={root.className} style={{ ...root.style, height: 600 }}><XlsxView client={client} /></div>
```

The views style themselves from design tokens on their root: `useThemeRoot(theme)` gives its class name and style (see [Theming](theming.md)). Without the stylesheet and that root they render unstyled, and like `DocViewer` they need a container with a height. Edit a document in one view at a time: a second `DocxView` of the same `client` shows the document too, but what is edited in one is not drawn in the other.

### Icons

Every icon the viewer draws, toolbars, menus, zoom, outline, Present and the add-sheet tab included, has a name (`IconName`, all of them in `ICON_NAMES`). `icons` replaces any of them, either as a map or as a resolver that is called for every icon:

```tsx
import { DocViewer, type IconName, type Icons } from '@p10node/office-engine'

// Define outside the host component so the map keeps its identity across renders.
const icons: Icons = { undo: <MyUndo />, redo: <MyRedo /> }

<DocViewer src={file} icons={icons} />
```

A name the map leaves out, or a resolver returning `undefined` / `null`, keeps the built-in icon, so a set can cover just part of the names. Your icon is rendered inside `<span class="de-icon">` whose font-size is the icon's size in pixels: draw it at `1em` (a bare `<svg>` child is sized to `1em` for you) and with `currentColor`, so it follows the theme. The resolver also gets `{ size }` in pixels.

The names exported in `ICON_NAMES` are stable public keys, including names originally used only inside the viewer.
New names may be added; existing keys must not be renamed as an internal refactor.

With [Lucide](https://lucide.dev) (`lucide-react`):

```tsx
import { Bold, Italic, ListTree, Plus, Presentation, Redo2, Replace, Search, Undo2, X, ZoomIn, ZoomOut, type LucideIcon } from 'lucide-react'

const LUCIDE: Partial<Record<IconName, LucideIcon>> = {
  undo: Undo2, redo: Redo2, bold: Bold, italic: Italic, search: Search, replace: Replace,
  zoomIn: ZoomIn, zoomOut: ZoomOut, outline: ListTree, close: X, present: Presentation, sheetAdd: Plus,
}
const lucide = (name: IconName) => {
  const C = LUCIDE[name]
  return C && <C size="1em" strokeWidth={1.8} />
}

<DocViewer src={file} icons={lucide} />
```

With [Phosphor](https://phosphoricons.com) (`@phosphor-icons/react`):

```tsx
import { ArrowArcLeft, ArrowArcRight, ArrowsLeftRight, ListBullets, MagnifyingGlass, MagnifyingGlassMinus, MagnifyingGlassPlus, Plus, PresentationChart, TextB, TextItalic, X, type Icon } from '@phosphor-icons/react'

const PHOSPHOR: Partial<Record<IconName, Icon>> = {
  undo: ArrowArcLeft, redo: ArrowArcRight, bold: TextB, italic: TextItalic, search: MagnifyingGlass, replace: ArrowsLeftRight,
  zoomIn: MagnifyingGlassPlus, zoomOut: MagnifyingGlassMinus, outline: ListBullets, close: X, present: PresentationChart, sheetAdd: Plus,
}
const phosphor = (name: IconName) => {
  const C = PHOSPHOR[name]
  return C && <C size="1em" />
}
```

The standalone views get the same icons from `IconsProvider`, which `DocViewer` uses internally; a nested provider falls back to the enclosing one for names it leaves out:

```tsx
import { IconsProvider, XlsxView } from '@p10node/office-engine'

<IconsProvider icons={lucide}>
  <div className="de-root"><XlsxView client={client} /></div>
</IconsProvider>
```

### UI texts

Viewer UI texts (titles, labels, menu entries, placeholders, dialogs, toasts, status lines such as "Page 1 of 5") come from one typed table, `Strings`, with the exceptions listed below. Only English UI texts with US spelling are included in the default viewer and standalone embed bundle. German and Simplified Chinese are separate optional imports: German uses standard German spelling with `de-DE` number/date formatting (for example `1.234.567,89`):

```tsx
import { DocViewer } from '@p10node/office-engine'
import { de } from '@p10node/office-engine/locales/de'
import { zhCn } from '@p10node/office-engine/locales/zh-cn'

<DocViewer src={file} strings={de} />     // German
<DocViewer src={file} strings={zhCn} />   // Simplified Chinese
```

The locale module is included only when your app imports it. The German table uses standard German spelling and `de-DE` formatting and numeric input. `locale="de-DE"` alone changes number/date formatting and numeric input while keeping English UI texts; it does not load German. With no table or formatting override, dates and grouped counts retain the browser's locale. Page/slide numbers, measurements, file sizes and zoom labels retain ASCII digits and a decimal point, as before. An explicit formatting tag applies to all of these displays. The English labels now use singular forms for counts of one. Sheet counts and paste limits use the active formatting locale or the browser default. Zoom percentages use Intl rounding, which can differ at exact halves.

`strings` merges over the enclosing `StringsProvider` (or English) key by key, so a group can be given in part. Nested providers and `DocViewer` inherit the outer texts and formatting. Undefined values do not replace inherited values: `strings={en}` changes the texts while retaining an enclosing formatting tag; also pass `locale="en-US"` to select US formatting explicitly. A value is a string, or a function where the text takes numbers or names. Count callbacks receive raw numbers for pluralization; callbacks that format grouped counts also receive the active formatting tag as their final optional argument. Hoist override objects outside render, or memoize them when they depend on props, to keep the provider value stable. To customize an imported language, spread that table and any groups you change:

```tsx
import { DocViewer } from '@p10node/office-engine'
import { de } from '@p10node/office-engine/locales/de'

const germanTexts = {
  ...de,
  file: { ...de.file, menu: 'Ablage' },
  docx: {
    ...de.docx,
    // (`selected`: the words of the selection, when there is one)
    status: (page: number, pages: number, words: number, locale?: string, selected?: number) =>
      `${page.toLocaleString(locale)}/${pages.toLocaleString(locale)} · ${selected === undefined ? '' : `${selected.toLocaleString(locale)}/`}${words.toLocaleString(locale)} ${words === 1 ? 'Wort' : 'Wörter'}`,
  },
}

<DocViewer src={file} strings={germanTexts} />
```

Views used on their own get their texts from a `StringsProvider` (English without one); `useStrings()` reads them in your own components:

```tsx
import { StringsProvider, useStrings, XlsxView } from '@p10node/office-engine'
import { de } from '@p10node/office-engine/locales/de'

const sheetTexts = { ...de, xlsx: { ...de.xlsx, addSheet: 'Neues Blatt' } }

<StringsProvider strings={sheetTexts}>
  <div className="de-root"><XlsxView client={client} /></div>
</StringsProvider>
```

For a regional variant, override only the texts that differ. The `locale` prop is a BCP 47 formatting tag and takes precedence over `strings.locale`; otherwise the local table’s locale takes precedence over the enclosing provider. With neither, displays use the defaults above. Malformed tags (for example `de_DE`) are ignored: a valid table or inherited tag still applies, otherwise the default formatting above is used. For display, well-formed but unsupported tags follow `Intl` fallback. Numeric input instead uses the engine’s default syntax when the resolved tag is missing or unsupported. For example, a host can use US English as the base and supply British formatting and selected British spellings:

```tsx
import { DocViewer, StringsProvider, en, type StringsOverride } from '@p10node/office-engine'

const usEnglish = { ...en, locale: 'en-US' }
const britishOverrides: StringsOverride = {
  edit: { textColor: 'Text colour' },
  format: { borderColor: 'Border colour' },
}

<StringsProvider strings={usEnglish}>
  <DocViewer src={file} locale="en-GB" strings={britishOverrides} />
</StringsProvider>
```

The same overrides work with `StringsProvider`, `mount()` and the web component's `strings` property. The example changes only those two labels; other text keeps the US English defaults. Override any other regional differences you need.

For a complete language of your own, pass a `Strings` table as `strings`. Starting from `en` (or `de` / `zhCn`) keeps untranslated entries as fallbacks; the following example only translates Cancel. Replace the remaining entries to complete the translation:

```ts
import { en, type Strings } from '@p10node/office-engine'

export const fr: Strings = { ...en, locale: 'fr-FR', common: { ...en.common, cancel: 'Annuler' } }
// <DocViewer src={file} strings={fr} />
```

The parts of the viewer that hold its own texts (bars, menus, dialogs, labels) say their language (`lang`), for screen readers: the table's `locale`, or its `lang` where the texts are in another language than the numbers and dates. It is English for `locale` alone or for a table of a few texts, and none for a whole table with neither. The document, its comments, headings and sheet names have the language of your page, which your own `<html lang>` says, also when you change it. Components of your own (`components`) set `lang` themselves. The names of keys in tooltips and menus are texts too (`keys`: `Strg`, `Umschalt`, `Eingabe` in German); Apple platforms show their symbols.

A host can keep its own language tables in its app and pass them through `strings`; no engine registration is needed. A new optional package locale follows the German and Chinese entries: add its typed table, a `src/locales/<code>.ts` entry and the corresponding build/package export. Locale parity tests check complete keys and nonempty texts.

For vanilla embeds, pass the same optional table to `mount(el, { src, strings: de })` or assign it to the web component:

```html
<script src="office-engine.embed.js"></script>
<office-viewer id="viewer" src="/file.xlsx"></office-viewer>
<script type="module">
  import { de } from './locales/de.js' // optional module next to the distributed embed bundle
  document.getElementById('viewer').strings = de
</script>
```

Document content stays in its original language. Default new sheet names, the author "Me" and new text box content also stay unchanged; the “Page 1 of 5” header/footer preset inserts text in the UI language. Font names, formula names and help, number format previews, host-provided labels and engine/transport errors (including main-thread fetch errors such as `HTTP 404 while fetching …`, collaboration errors such as `Document is still syncing`, and parsing-worker messages) are not translated by the table. Print, PDF and HTML export inherit the active UI table for viewer-generated labels; document content remains unchanged.

### Dates of a text file

A column of dates of a CSV or TSV file opens as dates ([Features](features.md#csv-text-markdown-html-and-svg)). Where the file itself does not say whether `05/12/2026` begins with the day or the month, the `dateOrder` open parameter does (`'dmy'` or `'mdy'`; also `xlsx.import`'s, and the `date-order` attribute of `<office-viewer>`); without it the column stays text. The viewer, opening a file alone, takes the order of its `locale` (none, where that writes the year first).

```ts
const doc = await DocumentClient.open(file, { dateOrder: 'dmy' })
```

In a room every copy reads the file for itself: give all of them, and the server that [compacts](collaboration.md) it, the same `dateOrder` (or none). The viewer's `locale` is not used there. A file the viewer read in that order is opened again when it is then shared; one edited by then is not, and joining fails with a message to save a copy and open the document again. A room whose history was made before operations revision 129 does not go on with a file that has columns of dates, as its operations were made on text.

### Numbers typed in a locale

`locale` (a BCP 47 tag) says how the numbers a person types are read: into a cell of a sheet, the font size box, the margins and column spacing of Page setup, the size in Header & footer. Its decimal and grouping separators, minus and percent signs and digits come from `Intl.NumberFormat`:

```tsx
<DocViewer src={file} editable locale="de-DE" />   // 1,5 → 1.5; 1.234,5 → 1234.5; 50 % → 0.5; 1.5 stays text
<DocViewer src={file} editable locale="fr-FR" />   // 1 234,5 (any space) → 1234.5
<DocViewer src={file} editable />                  // as before: 1.5 and 1,234.5; 1,5 stays text
```

- With no supported tag from the prop, local table or enclosing provider, numeric input uses a decimal point and commas grouping by thousands. The browser’s language does not affect numeric input.
- The whole text is read as one number or not at all: `12,5` without a locale is not 12, `1.5` with `de-DE` is not 15, `0.250` is not 250. A cell keeps what is not a number as text; a field keeps its previous value (the font size box shows it again, Page setup disables Apply). The rules, grouping included: [Features](features.md#numbers-typed-in-a-locale).
- What is saved is the number (`<v>1.5</v>`), the same in every locale; changing `locale` changes no value of a workbook. A number edited again shows the locale's decimal separator (`1,5` in the formula bar and the cell), which reads back as the same number.
- Cells show numbers with the same separators, and the built-in formats 14 and 22 the locale's short date ([Features](features.md#numbers-typed-in-a-locale)). The worker is told per call: `xlsx.block`, `xlsx.copy`, `xlsx.listValues` and `xlsx.filterValues` (`labels`) take a last argument, and `xlsx.find` / `xlsx.replace` the option `shown`, of the shape `{ decimal: ',', group: '.', date: 'dd.mm.yyyy' }`; left out, cells read as the file has them.
- `CellInput.value` is a number written as it is, in place of reading `input` (which a Text cell takes).
- Formulas are not localized: `=1.5+A1`, `=SUM(1,5)` and the English function names, whatever the locale. The dates written as text in them are read in one order by everyone; the `locale` of the `xlsx.set` that types the first one that could be either (`"05/12/2026"`) says which, without one the day first ([Features](features.md#numbers-typed-in-a-locale)). `year: 0` leaves it as it is.
- With `locale`, the Page setup and Header & footer fields are text fields read by the same rules; without it they stay the browser's number fields.
- Collaboration: a number is read where it is typed and the shared `set` operation carries it, so every participant, and a server replaying the log with `compact`, holds the same whatever their number data.

For standalone views or controls, wrap them in `<StringsProvider locale="de-DE">` or supply a table with that locale. The worker also accepts the tag directly in `client.call('xlsx.set', sheet, cells, { locale: 'de-DE' })`; `mount(el, { src, locale: 'de-DE' })`; `<office-viewer locale="de-DE">`.

`locale` also says how a typed date is read: the order of day and month, the separator and the month names ([Features](features.md#what-is-typed-into-a-cell)). `client.call('xlsx.set', sheet, cells, { locale, year })`: `year` is the one a date typed without a year takes (left out: this year); `year: 0` says the inputs are not typing (the fields of a file), and only the forms read before (`yyyy-mm-dd`, `d/m/yyyy`, numbers) are converted. A shared cell edit carries what each input was read as where it was typed (`CellInput.read`), so every participant holds the same.

### Fonts

The library ships no font files. Text is shown in the fonts the browser has, and where a line or a page breaks depends on them: a document in Calibri on a machine without Calibri is set in another font and breaks elsewhere. Documents name metric-compatible fallbacks after their fonts (the same widths, under the SIL Open Font License), so supplying those files is enough for most Office documents to break as they do in Office:

| Document font          | Fallback                 |
|------------------------|--------------------------|
| Calibri, Calibri Light | Carlito                  |
| Cambria                | Caladea                  |
| Arial, Helvetica       | Liberation Sans, Arimo   |
| Times New Roman        | Liberation Serif, Tinos  |
| Courier New            | Liberation Mono, Cousine |

```tsx
import { DocViewer, type FontSource } from '@p10node/office-engine'

// Served by your app (Carlito and Caladea: Google Fonts / Debian fonts-crosextra-*; Liberation: github.com/liberationfonts)
const fonts: FontSource[] = [
  { family: 'Carlito', src: '/fonts/Carlito-Regular.ttf' },
  { family: 'Carlito', src: '/fonts/Carlito-Bold.ttf', weight: 700 },
  { family: 'Carlito', src: '/fonts/Carlito-Italic.ttf', style: 'italic' },
  { family: 'Carlito', src: '/fonts/Carlito-BoldItalic.ttf', weight: 700, style: 'italic' },
  { family: 'Caladea', src: '/fonts/Caladea-Regular.ttf' },
  { family: 'Liberation Sans', src: '/fonts/LiberationSans-Regular.ttf' },
  { family: 'Liberation Serif', src: '/fonts/LiberationSerif-Regular.ttf' },
  { family: 'Liberation Mono', src: '/fonts/LiberationMono-Regular.ttf' },
]

<DocViewer src={file} fonts={fonts} />
```

| `FontSource`   | Type                                               | Notes                                                                                 |
|----------------|----------------------------------------------------|---------------------------------------------------------------------------------------|
| `family`       | `string`                                           | The name text asks for: a fallback (`Carlito`) or the document's own name (`Calibri`) |
| `src`          | `string \| ArrayBuffer \| ArrayBufferView \| Blob` | A URL (resolved against the page) or the file's bytes: TTF, OTF, WOFF, WOFF2          |
| `weight`       | `number \| string`                                 | CSS `font-weight` of the file: `700`, `'bold'`, `'100 900'` for a variable font       |
| `style`        | `string`                                           | `'normal'`, `'italic'`, `'oblique'`                                                   |
| `unicodeRange` | `string`                                           | CSS `unicode-range`, when a family comes in several files                             |

- **Which name**: under a fallback's name (`Carlito`), the file is used where the original is not installed, and a machine that has Calibri keeps it. Under the document's own name (`Calibri`), it is used everywhere, before an installed font of that name.
- **When**: a file is fetched when a document whose text is set in its family is shown (through the fallback list too: a declared `Carlito` is fetched for a document in Calibri), not before. Nothing is fetched when no font is declared. The faces are added to the page's `document.fonts` (the `FontFace` API, no stylesheet) and shared by the viewers on the page that declare the same file; they are removed when no viewer declares them any more.
- **Layout**: a document is measured and paginated once the fonts it uses are loaded. A file that fails to load is reported to `onError` and in the console, and the text is shown in the next font of its list; one that takes more than 3 s is not waited for any longer: the document is laid out without it, and again when it arrives (the page in view and the caret stay where they are). A font the page provides itself (an `@font-face` of the host page) that arrives late also has the document laid out again. So does one the page adds loaded already with `document.fonts.add(face)`, or takes out with `delete`, which the browser announces by no event: a document keeps one hidden line in each family it is set in and looks at the set when such a line changes size, so there is nothing to call. (The line has Latin, Cyrillic, Greek, Arabic, Hebrew, Thai, Devanagari and Chinese, Japanese and Korean letters: a face whose `unicodeRange` has none of them is not noticed this way.) Spreadsheets fit numbers to their columns again; slides are laid out by the browser and follow by themselves. Printing and *Download as PDF* use the same files. The viewer also gives the list to its worker (`fonts.set`), so that a workbook's pages on paper, and `pdf` called on the viewer's client, are measured and drawn from them (a viewer without `fonts` leaves the worker's fonts as they are).
- **Only from the host**: fonts are taken from this list only. A document's font names pick among them, and fonts embedded in a document (`word/fontTable.xml`) are not read.

### PDF files

A PDF file is shown as it is, view only: its pages are drawn by [pdf.js](https://mozilla.github.io/pdf.js/), which the
host gives the viewer in `pdfjs`. The library does not bundle it: `pdfjs-dist` (4 or later) is an optional peer
dependency, loaded when a PDF file is opened, never before. Without `pdfjs` a PDF file says it cannot be shown and
offers its download.

```tsx
import { DocViewer } from '@p10node/office-engine'
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url' // Vite; another bundler: its own way to a file's URL

// imported by your bundler, in a chunk of its own, the first time a PDF file is opened
const pdfjs = async () => {
  const lib = await import('pdfjs-dist')
  lib.GlobalWorkerOptions.workerSrc = workerUrl
  return lib
}

<DocViewer src={file} pdfjs={pdfjs} />
```

| `pdfjs`                                    | What it is                                                                                                       |
|--------------------------------------------|------------------------------------------------------------------------------------------------------------------|
| `() => import('pdfjs-dist')`               | A function that imports the module (set `GlobalWorkerOptions.workerSrc` there, as above)                         |
| `'/static/pdfjs/build/pdf.min.mjs'`        | The address of the module file, on your server or a CDN; imported as it is, its worker taken beside it           |
| the module itself                          | `import * as pdfjs from 'pdfjs-dist'`, already loaded                                                            |
| `{ module, assets: '/static/pdfjs/' }`     | One of the above, and where pdfjs-dist's `cmaps/`, `standard_fonts/` and `wasm/` folders are served              |

- **Assets**: the character maps of Chinese, Japanese and Korean fonts a file does not embed, the 14 standard fonts when not embedded, and the JPEG 2000 / JBIG2 decoders come from pdfjs-dist's `cmaps/`, `standard_fonts/` and `wasm/` folders. Given by its address (`…/build/pdf.min.mjs`), the module has them found beside it (`…/`); otherwise give `assets`, or pdf.js does without them (such text in a font of the system, such pictures left out).
- **Reading**: the file is read in blocks of 256 KB as pdf.js asks for them (in the worker, also from a URL with HTTP Range), so a large file shows its first page before it is read through. Only the pages near the view are drawn; a page's picture is drawn again for a new zoom once the zoom has stopped changing, at most 4096 × 4096 pixels.
- **Text**: each page has its text laid over its picture: it is selected with the mouse (across lines and pages, also from the gaps between lines), copied, and found by the browser's find (`Ctrl+F`) in the pages near the view. `Ctrl+A` selects the pages.
- **Links and bookmarks**: links to `http(s)`, `mailto` and `tel` open in a new tab (others are not links); links to a place in the file go there. The file's bookmarks are the controller's `outline` (kind `'headings'`, the one in view `current`), and `goto(id)` goes to one.
- **Notes**: the notes of the file's annotations have marks on the page that open them, read only; `comments={false}` hides the marks. They are not in the comments panel, and the host is not told of them.
- **Zoom and pages**: `'fit'` fits the page width (up to 125 %), the zoom control, `setZoom`, `zoomIn` / `zoomOut`, `gotoPage(n)`; `page` and the status line follow the page in view.
- **Password**: a protected file asks for its password (a wrong one asks again); cancelled, it says so.
- **File menu**: Download as gives the file itself (`.pdf`, byte for byte) and its text (`.txt`, page after page); Document details its title, author, subject, pages, page size, PDF version, application and producer; Print (`Ctrl+P`) prints the file itself (the browser's PDF viewer in a hidden frame; where that cannot print, the file opens in a new tab). Save, Edit, comments and collaboration are off, and `onSave` is not called.
- **Not yet**: a find bar over the whole file, page thumbnails, filling forms, writing notes, rotating pages. `@p10node/convert` refuses a PDF file (`code: 'unsupported'`).
- **CSP**: pdf.js runs in its own worker (`worker-src` must allow its URL) and is given `isEvalSupported: false`, so it needs no `unsafe-eval`.

## Password-protected files

A .docx, .xlsx, .pptx, .doc, .xls or .ppt encrypted with a password (see [what is read](features.md#password-protected-files)) opens once it is given.

**The viewer** asks for it with the dialog it asks for a PDF file's (your `Dialog`, with `components`), again after a wrong one, also when `headless`. The document is `loading` meanwhile. While a field of your page outside the viewer has the focus (the user is typing there when you change `src`), the dialog leaves it there, and takes it when the user clicks or tabs into the viewer. `onError` is not called for a wrong password; it is called once when the dialog is cancelled, with an error whose `code` is `'password-required'`, and the viewer says that the file is protected.

**A saved file has no password**, whatever the one opened had: `onSave` gets an ordinary Office file. The viewer tells the user when the file opens (if it can be saved) and after the first save; `client.info.encrypted` tells you, for a warning of your own or to encrypt the file again on your side:

```tsx
<DocViewer src={file} onLoad={(client) => setWasProtected(!!client.info.encrypted)} onSave={upload} />
```

**Without the viewer**, pass `password` to `DocumentClient.open` and read `code` on the error (a `PasswordError`):

```ts
async function openProtected(file: Blob) {
  let password: string | undefined
  for (;;) {
    try {
      return await DocumentClient.open(file, { password })
    } catch (e) {
      const { code } = e as { code?: string }           // 'password-required' | 'wrong-password'; none for any other error
      if (code !== 'password-required' && code !== 'wrong-password') throw e
      const given = await askTheUser(code === 'wrong-password')
      if (given === null) throw e
      password = given
    }
  }
}
```

- `useDocument(src, { password })` opens the file again when `password` changes; its `error` has the same `code`. Its fourth argument, `(wrong, signal) => Promise<string | null>`, is asked for the password instead (`null`: none is given). Its `retry()` opens the source again after an open that failed.
- A file that is not encrypted ignores `password`. Protection the engine does not read (rights management…) is an ordinary error without a `code`: no password would open it, so do not ask for one.
- The password is not in any error, event or address, and nothing stores it.
- Each try opens the file anew: a URL is requested again for each (pass a `Blob` to download it once).

## Without a React build

```html
<script src="office-engine.embed.js"></script>   <!-- dist/, bundles React + worker -->

<office-viewer src="/files/report.docx" style="height:600px"></office-viewer>

<input id="pick" type="file">
<div id="v" style="height:600px"></div>
<script>
  const viewer = OfficeEngine.mount(document.getElementById('v'), { src: '/files/deck.pptx' })
  document.getElementById('pick').onchange = (e) => viewer.update({ src: e.target.files[0] })
  // viewer.destroy()
</script>
```

`<office-viewer>`: attributes `headless`, `src`, `name`, `language` (a source file's, as the prop), `editable`, `toolbar="false"`, `thumbnails="false"`, `save="false"`, `download="false"`, `file-menu="false"`, `open="false"`, `about="false"`, `native-odf`, `date-order` (`"dmy"` or `"mdy"`, see [dates of a text file](#dates-of-a-text-file)), `auto-format` (`"links lists typography"`, some of them, or `"false"`; see `autoFormat`), `capture-select-all="false"`, `warn-before-leaving="false"`, `theme="dark"` (or `"auto"`), `locale="de-DE"` (number/date formatting and numeric input), `collab` / `room` / `user` / `base` (real-time collaboration; `user` also writes the comments), `keep-unsent="false"` (changes a room does not have yet are [not kept on the device](collaboration.md#changes-kept-on-the-device)), `comments="false"`, `fonts` (a JSON list of `FontSource` with URLs: `fonts='[{"family":"Carlito","src":"/fonts/Carlito-Regular.ttf"}]'`), `pdfjs` (the address of pdf.js's module file: `pdfjs="/static/pdfjs/build/pdf.min.mjs"`, see [PDF files](#pdf-files)); properties `.file = File`, `.icons` (map or resolver, as `icons` above) `.strings = { … }` (see [UI texts](#ui-texts)) `.fonts` (as `fonts` above, bytes too; it wins over the attribute) and `.pdfjs` (as `pdfjs` above; it wins over the attribute), and `.controller` (see [headless mode](#headless-mode)); events `load`, `error` (`detail`: the `Error`; of a document that could not be opened, a font that could not be loaded, a save that failed, and [a fault while the viewer is drawn](#when-the-viewer-fails)), `comment` (`detail`: a `CommentEvent`), `dirty`, `rename` and `save` (see below).

**Saving into your page and hearing of changes.** With `save="host"` the element gives the saved file to your page, by its `save` event, and downloads nothing (so it works with `download="false"` too):

```html
<office-viewer id="doc" src="/files/report.docx" editable save="host"></office-viewer>
<script type="module">
  const el = document.getElementById('doc')
  el.addEventListener('save', (e) => {
    const { file, name } = e.detail // a Blob, and its name
    e.detail.waitUntil(upload(file, name)) // stored when the promise resolves; rejected: still unsaved, and the viewer says so
  })
  el.addEventListener('dirty', (e) => (saveButton.disabled = !e.detail.dirty))
  el.addEventListener('rename', (e) => (title.textContent = e.detail.name))
  saveButton.onclick = () => el.controller.save().catch(() => {})
</script>
```

- A listener that has the file at once calls `e.preventDefault()` in place of `waitUntil`. When no listener does either, the save fails and the changes stay unsaved: nothing is called saved that nobody took. `waitUntil` works only while the event is handled, not after an `await`.
- A save that failed also fires `error`, as `onError` of the props does: its `detail` is the `Error` the viewer shows, so do not read every `error` as "could not be opened" (`load` tells that it was); [a fault while the viewer is drawn](#when-the-viewer-fails) fires it too. The message is that of the `Error`, or the text, your promise was rejected with. For anything else it is `bar.notStored` of the [UI texts](#ui-texts), with what you gave as the error's `cause`. When no listener took the file, the console says so.
- The listener must not wait for `controller.save()`: that promise settles only when the listener's own has.
- `dirty` is `onDirtyChange` and `rename` is `onRename` of the [props](#file-menu), with or without `save="host"`. The events do not bubble.
- An element that is moved (`otherBox.append(el)`) keeps its document with the changes. One that is taken out and put back later, after your code has ended its turn, opens its file again: its unsaved changes are gone, and `dirty` says `false`. Save before you take it out.

## Core API (no React)

```ts
import { DocumentClient } from '@p10node/office-engine/core'

const doc = await DocumentClient.open(fileOrUrl, { onProgress: console.log })
doc.kind                                   // 'docx' | 'xlsx' | 'pptx' | 'pdf' (a PDF file, read with 'pdf.read')
doc.info.from                              // 'pages' / 'keynote' / 'numbers' / 'visio' / 'eml' / 'msg': an Apple or Visio file, converted to docx / pptx / xlsx / pptx,
                                           // or a mail message (.eml / .emlx, .msg / .oft) as docx (view only)
doc.info.mail                              // a mail message: { subject, attachments: [{ name, type, size, in? }] }; `in`: the file
                                           // is of an attached message ({ message: its number, path: subjects down to it })
await doc.call('mail.attachment', 0)       // an attachment's file (a Blob of its type)
// open(src, { mail: { texts: { from: 'Von', … }, locale: 'de-DE' } }): the words of a message's header and the locale of its dates
doc.info.imported                          // 'csv' / 'tsv' / 'text' / 'markdown' / 'html' / 'svg' / 'mermaid' / 'plantuml' / 'graphviz' / 'code': a plain file, built as xlsx / docx (editable)
doc.info.language                          // 'code' (a source file): its language, 'typescript' / 'python' / 'json'… (the hint's own word when it is not one the highlighter knows)
doc.info.converted                         // 'doc' / 'xls' / 'ppt' / 'rtf' / 'odt' / 'ods' / 'odp': converted to docx / xlsx / pptx (editable, saved as such; an .odt as .odt with `nativeOdf`)
// open(src, { password }): a .docx / .xlsx / .pptx / .doc / .xls / .ppt encrypted with one; without the right one the error has a `code` (see Password-protected files)
doc.info.encrypted                         // true: it was opened with a password. What 'save' gives has none
doc.info.ext                               // 'xlsm' / 'xltx' / 'docm' / 'dotx' / 'pptm' / 'potx' / 'ppsx' …: the file is that variant, and is saved as it (undefined: plain docx / xlsx / pptx); 'odt': an .odt that is saved as one
doc.info.protection                        // a Word document that is protected: { edit: 'readOnly' | 'comments' | 'trackedChanges' | 'forms', password?: true }. The views follow it; `doc.call('docx.edit', …)` and the other calls are not refused: an application that makes changes of its own looks here first. Only `docx.settle`, which accepts or rejects all changes, rejects with an `Error`, unless `doc.unlocked` was set to true (*Edit anyway* does)
doc.info.trackRevisions                    // true: a Word document whose changes are to be tracked
doc.info.signed                            // true: the file has a digital signature (not checked). 'save' after a change leaves it out
// open(src, { nativeOdf: true }): an .odt is saved as .odt, what was not edited kept as it is in the file (default: saved as .docx)
doc.on('docx:blocks', (blocks) => {})      // docx: streamed blocks
await doc.call('docx.start')
doc.call('xlsx.load', 0)                   // xlsx: stream sheet
doc.on('xlsx:progress', (p) => {})
await doc.call('xlsx.block', 0, 1000, 1100) // formatted cells, rows [1000, 1100)
await doc.call('pptx.slide', 12)           // slide model with layout/master/theme resolved
await doc.call('pptx.setText', 12, sid, [{ runs: [{ text: 'Hi' }] }], undefined, true, { h: 120 }) // the paragraphs of a shape's text; the last argument: the size the text takes as laid out (px, with its insets; `w` where lines do not wrap), which a shape that grows to its text (`text.autofit` is 'shape') is given in the same undo step. Nothing is measured in the worker: without it the shape keeps its size
await doc.call('pptx.shapes', 12, [{ op: 'delete', top: 3 }]) // shapes of a slide deleted, by the ids its model has as `top`, in one undo step; the slide as it is then. A placeholder that holds something becomes an empty one, with another id: the answer's `left` lists those, and deleting them takes them off the slide
await doc.call('pptx.shapes', 12, [{ op: 'format', top: 3, step: 1 }]) // all the text of a shape one size larger. Called so, the shape keeps its height: nothing is measured in the worker (the viewer's own commands do it)
await doc.call('pptx.shapes', 12, [{ op: 'fit', top: 3, sizes: [[sid, { h: 120 }]] }]) // what the text of shape `sid` (`top`, or one inside that group) takes now, as for `pptx.setText`: a shape that grows to its text is given it. A call of `fit` alone is a part of the last undo step of the slide, and does nothing when that step is undone
await doc.call('pptx.shapes', 12, [{ op: 'xfrm', top: 3, box, size: { h: 120 } }]) // a shape moved, resized or turned; `size`: what its text takes at the new width (a shape that grows to its text gets that height, whatever `box` says)
await doc.call('xlsx.set', 0, [{ r: 4, c: 1, input: '=SUM(A1:A4)' }])
await doc.call('xlsx.set', 0, [{ r: 5, c: 1, input: '1.234,5' }], { locale: 'de-DE' }) // numbers typed in a locale: 1234.5
const set = await doc.call('xlsx.set', 0, [{ r: 6, c: 1, input: '$1,234,567.50' }])
await doc.call('xlsx.sheetOp', 0, { op: 'widen', cols: [{ c: 1, px: 120 }], joins: set?.step }) // columns widened for what that edit wrote: one Undo takes back both, whatever was edited in between (undone meanwhile: nothing is widened)
await doc.call('xlsx.sheetOp', 0, { op: 'rowHeight', r0: 0, r1: 9 }) // without `px`: the heights of those rows are taken away (hidden ones keep theirs), so that each is as high as what it holds needs, as after AutoFit. No step where none has a height
const clip = await doc.call('xlsx.copy', 0, { r0: 0, c0: 0, r1: 9, c1: 2 })   // cells as they are (values, formats, formulas) + `text` for the clipboard. Rows a filter hides (the sheet's or a table's) are left out, and `rows` then says which row each row of `cells` is (hand it on as `from.rows`); each cell of `cells` carries what else it holds (hyperlink, rich text, a picture placed in it, the mark of an array formula, over several cells where all of them are copied; hand the cells on as they are), and `size: [rows, columns]` is there when the range copied goes on past `cells`: hand it on as the paste's `size`, so that the empty cells at the end of the block empty what they land on; a link in a copied cell names what it named when it was copied, so a host that inserts or deletes rows or columns between `copy` and a `paste` with `moved` gets the old `location`; a fourth argument `true` takes them too (cells to cut)
await doc.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: 20, c0: 0, r1: 29, c1: 2 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 0 } }) // `moved: true, clears: true`: the cells are moved: taken from `from`, where they still are, with what reads them following, in one undo step
await doc.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: 0, c0: 0, r1: 9, c1: 0 }, dir: 'down' }) // A2:A10 take what A1 holds (formulas keep their relative references); `dir: 'right'` fills across. With `src` (the first row or column of `range`) and no `mode`, that one is not among the cells the edit reports and Undo goes back to
await doc.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: 0, c0: 0, r1: 9, c1: 0 }, dir: 'down', mode: 'series', src: { r0: 0, c0: 0, r1: 1, c1: 0 } }) // Excel's Fill Series: A3:A10 continue what A1:A2 hold: numbers and dates by their least-squares line (their difference for two, a step of 1 for one), dates whole months apart by those months, English names of days and months, quarters ("Q4" -> "Q1") and ordinals ("1st" -> "2nd"), text that ends in a number counted up ("Item 1" -> "Item 2"; "week 09" -> "week 10"; in a mixed block, the texts with the same words before the number are each a series of their own), each new cell in the format of the source cell whose turn it is, anything else repeated as a block (formulas with their relative references). `src` must be the first rows (columns) of `range`, else it fails before changing anything. `names` (also with `auto`): more lists of names that go on, the first after the last, up to 8 of 12 names (`[['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So']]`)
await doc.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: 0, c0: 0, r1: 9, c1: 1 }, dir: 'down', mode: 'auto', src: { r0: 0, c0: 0, r1: 1, c1: 1 } }) // what dragging the fill handle does: as Excel, each column (row, for `dir: 'right'`) is decided on its own from its source cells: two or more numbers or dates continue (dates at uneven steps are repeated), one number is copied, or counted up where `src` holds a text, a date or TRUE beside it, one date, name, quarter, ordinal or text with a number goes on, anything else is repeated as a block. Same `src` rules as `series`; the result's `filled` is 'series' when a column continued, else 'copy'
// `xlsx.figures` (sheet, { r, c }, those figures) writes `sumText` and `averageText` again for another active cell, without counting
const sum = await doc.call('xlsx.stats', 0, { r0: 0, c0: 0, r1: 1048575, c1: 0 }) // { count, numericCount, sum, errors?, sumText?, averageText?, partial? } of a range, as the status bar shows it (a list of ranges in place of one: each cell of them counted once; a third argument `{ r, c }`: the active cell, in whose number format `sumText` and `averageText` are written, else in that of the first number; a fourth: the reader's signs, as for `xlsx.block`; `errors`: cells with an error value, which `sum` leaves out): rows hidden by a filter (the sheet's or a table's) are left out; `partial: true` when the range is cut short: more than 4 million rows of a CSV read from the file by pages (only the first 4 million are counted)
await doc.call('xlsx.names', 0) // [{ name: 'Rate', of: 'Sheet1!$B$1' }]: the names a formula of the sheet can use, by the alphabet (defined names, its own over the workbook's, and tables), with what each stands for; hidden ones are left out
await doc.call('xlsx.unlocked', 0) // a protected sheet: its unlocked cells, those of the ranges everyone may edit among them, `[{ r0, r1, cols: [[first, last], …] }, …]` by runs of rows; undefined when it is not protected
await doc.call('xlsx.noteBoxes', 0) // the notes set to stay visible: `[{ id, r, c, from: { r, c, dx, dy }, to, text, named, fill }, …]`, the cells as the file has them
await doc.call('xlsx.fillTarget', 0, { r0: 0, c0: 1, r1: 0, c1: 1 }) // the last row a double click on the fill handle fills to: the end of the data beside the selection (left column first, then right); null when there is none
const look = await doc.call('xlsx.formats', 0, { r0: 0, c0: 0, r1: 2, c1: 0 }) // the formats of A1:A3 as a block (`{ xfs: [[1], [2], [3]] }`: style indexes, row by row)
await doc.call('xlsx.format', 0, { r0: 0, c0: 4, r1: 5, c1: 4 }, { block: look })   // paint format: the block repeated over E1:E6, one undo step
await doc.call('xlsx.format', 0, [{ r0: 0, c0: 0, r1: 0, c1: 1 }, { r0: 2, c0: 3, r1: 2, c1: 3 }], { border: 'outer' }) // several ranges (100 at most): each with an outline of its own, one undo step
await doc.call('xlsx.sheetOp', 0, { op: 'clear', range: { r0: 0, c0: 3, r1: 1048575, c1: 3 } })   // a whole column, every row of it
await doc.call('xlsx.pasteTable', 0, { r: 20, c: 0 }, [[{ text: '00123', v: '00123' }, { text: '12,5%', v: 0.125, numFmt: '0.0%', look: { b: true } }]], { locale: 'de-DE' }) // cells as another program has them, from that place on (rows a filter hides are passed over): `v` is the value (a string is text), without it `text` is read as typed; `numFmt`, `look`, `borders`, `link` and `span: [rows, columns]` (the places it covers are null) go with it. One step of undo
await doc.call('xlsx.sheetOps', 0, [{ op: 'deleteRows', at: 8, n: 1 }, { op: 'deleteRows', at: 4, n: 2 }]) // operations made one after the other as one step of undo (100 at most): one that is refused refuses them all. The result is that of the last, `earlier` holds those before it, also of `xlsx.undo` and `xlsx.redo`. In a room each is an operation of its own, checked against the sheet as it was before the first: one that only the operations before it make impossible is left out, and those are made. Those before the last are told by `collab:xlsx`. A third argument `true`, for operations on cells (none that moves rows or columns): in a room they too are done all or none, in one batch and as one step of undo
await doc.call('xlsx.set', 0, [{ r: 4, c: 1, input: '2026-12-29', value: 46385, fmt: 'yyyy-mm-dd' }]) // the number as it is, with the number format the cell gets, in one step (a cell formatted as Text holds `input`)
await doc.call('xlsx.sheetOp', 0, { op: 'validate', range: { r0: 1, c0: 1, r1: 99, c1: 1 }, rule: { values: ['Red', 'Green'] } }) // B2:B100 take a value of a list (`rule: { source: 'Lists!$A$1:$A$9' }`: held by cells; `strict: false`: others too; `rule: null` takes the validation off)
await doc.call('xlsx.sheetOp', 0, { op: 'link', range: { r0: 0, c0: 0, r1: 0, c1: 0 }, link: { to: 'https://example.com' }, text: 'Our site' }) // the link of A1 (`{ at: 'Sheet2!A1' }`: a place in the workbook; `null`: none), with the look of one; `text`: what the first cell says when it is empty; 10,000 cells at most, an address or place of 2,079 characters, and 65,530 links on a sheet, as Excel takes them: more is refused
await doc.call('xlsx.set', 0, [{ r: 4, c: 1, input: 'www.example.com', link: true }]) // as typed by a person: an address alone in its cell is its link too (one that is too long, or has no room on the sheet, stays text)
await doc.call('xlsx.nameOf', 0, { r0: 1, c0: 1, r1: 1, c1: 1 }) // 'Rate': the name of exactly these cells (a defined name, or a table whose data they are), if any
await doc.call('xlsx.placeOf', 0, 'Rate', { r: 0, c: 0 }) // { sheet: 0, r0: 1, c0: 1, r1: 1, c1: 1 }: the cells an address, a range or a name stands for, read at that cell; undefined: none. Of a list (`A1:B2,D4`) or a name of several areas the others are `more: [range, …]`
await doc.call('xlsx.listValues', 0, 1, 1) // { values, inputs, capped? }: the list of B2 as shown, and what `xlsx.set` takes for each
await doc.call('xlsx.set', 0, [{ r: 1, c: 1, input: 'Pink' }], { validate: true }) // as typed by a person: fails with the message of the list that does not take it, or with what keeps a formula from being one Excel reads ([Features](features.md#formulas-excel-reads); without `validate` every value goes in, such a formula as its text)
await doc.call('xlsx.set', 0, [{ r: 4, c: 1, input: '5' }], { grow: true }) // as a person enters it: a table beside takes it in, a formula in an empty column of one fills it (a step of Undo of its own; `paste` takes `grow: true` too)
await doc.call('xlsx.sheetOp', 0, { op: 'table', table: 'Table1', down: [4, 4] }) // the table takes in these rows under it (`right`: columns right of it), as far as they touch it and hold something (the first new row may be empty)
await doc.call('xlsx.addRow', 0, 'Table1') // the row Tab in its last cell adds (`addedRow`), or null where it takes none
await doc.call('xlsx.set', 0, [{ r: 3, c: 1, input: '2' }], { validate: true, addRow: 'Table1' }) // the entry, and then that row: nothing follows a refused entry; `rowRefused` where the entry is made and the row could not be
await doc.call('xlsx.set', 0, cells, { around: true }) // lines of a pasted text laid over the rows a filter shows: fails where they would reach cells below the filter's range that hold something
await doc.call('xlsx.sheetOp', 0, { op: 'filter', range: { r0: 0, c0: 0, r1: 99, c1: 3 } })       // the sheet's filter over A1:D100 (row 1 is its header); `range: null` takes it off
await doc.call('xlsx.sheetOp', 0, { op: 'filterBy', col: 1, shown: ['Red', ''] })               // column B shows the rows of "Red" and of blank cells; `shown: null` clears it
const list = await doc.call('xlsx.filterValues', 0, 1) // { values, shown, capped?, other? }: what column B shows in the rows the other columns let through, and what is checked
// the filter of a sheet comes with `xlsx:progress` once it is read, and with `layout` of every edit result: `filter: { range, cols } | null`
await doc.call('xlsx.import', 0, csvFile, { name: 'cities' }) // a new sheet after sheet 0 with the rows of a CSV / TSV, streamed in when loaded. `name`: the sheet's, as given; without one, the file's without its extension. The result's `added` is the path of the sheet. In a shared session the others are sent its cells, and the call answers once they are all in the room
await doc.call('xlsx.text', 0, ',') // the sheet as CSV (a Blob; '\t' for TSV), the values as shown
await doc.call('xlsx.text', 0, 'csv') // the same in the form of the CSV it was opened from (or 'tsv'): separator, decimal mark, quotes, line breaks, encoding (the Blob's type names one that is not UTF-8). A fourth argument `{ decimal: ',', group: '.' }`: the reader's signs, for a sheet that was no CSV
// open(src, { residentCells: 12_000_000 }): cells of a CSV / TSV kept in memory; the other rows are read from the file as they are shown
// open(src, { encoding: 'windows-1258' }): the encoding of a text file (CSV, TSV, text, Markdown, HTML…), a TextDecoder label; without it the
// byte order mark, the declared charset, what a web page / XML / SVG file declares itself, UTF-8, then (Vietnamese text) Windows-1258, then Windows-1252 decide. An unknown label is an error
// open(src, { language: 'python' }): a text file is source code in this language (as the `language` prop)
// the worker also emits `warning` ({ text, unsigned }) when a file opened but not whole (a CSV with more than 16,384 columns, or with a quote
// that is never closed) and when formulas show #VALUE! for want of rows of a paged sheet (the viewer shows it as a message),
// and when an edit or a save leaves more number formats than Excel opens (206).
// `unsigned: true`: the file just saved has no digital signature any more, the one opened had
// `save` and `xlsx.text` reject while a sheet's load has failed: what they would write lacks the rows that did not arrive
const comments = await doc.call('comments.list')  // DocComment[]: threads are roots + replies (threadsOf)
doc.on('comment', ({ id, c }) => {})       // a comment set / deleted (c null), here or by a collaborator; also sent when Accept all, Reject all or their Undo changes its text
await doc.call('comments.set', c.id, { ...c, done: true }) // XLSX / PPTX threads carry their place (`at`); in XLSX a text over 32,767 characters rejects,
                                                     // also one the file came with, once it was deleted here
// a place on a slide is `{ slide, x, y }` (px); with `on: { shape, x, y }` the thread goes with that shape (its `top`): `x` and `y` of `on` are the way
// from the shape's top left corner, and the outer ones where that is on the slide now (setting these alone moves nothing)
// in a workbook or a presentation a thread is kept whole: deleting it (`null`) deletes its replies, and a reply to a thread that is not there is not kept:
// an import sets each thread before its replies
const blob = await doc.call('save')        // edited file
await doc.call('save', undefined, { time: new Date(), by: 'Ann' }) // …that says when it was changed, and by whom
const docx = await doc.call('save', 'docx') // an .odt opened with `nativeOdf`: the Word document it is edited as
await doc.call('plain.source')             // text of a Markdown / HTML / diagram / source file (null for other files)
await doc.call('plain.original')           // a source file's bytes as opened (null for other files)
await doc.call('plain.file')               // { bytes, form: { encoding, bom, html } }: what a text is written over, in the form of the file (null when plain.source is)
doc.destroy()

// syntax colors, DOM-free (the tokenizer of the code view, the Markdown code blocks and @p10node/markdown)
import { highlight, highlightLines, languageOf } from '@p10node/office-engine/core'
highlight('ts', 'const a = 1') // [['k', 'const'], ['', ' a = '], ['n', '1']]: c comment, k keyword, s string, n number / constant,
                               // f function, y type, a attribute / property, t tag, m meta, o operator ('' plain)
languageOf('c++')              // 'cpp' (undefined: a language it does not color)
```

**Filtered rows.** `xlsx.format`, `xlsx.replace` and the `clear`, `fill` and `paste` of `xlsx.sheetOp` leave the rows a filter hides as they are (the sheet's filter, or that of a table on it: a layout names the latter as `tableFilters`); a `paste` writes the rows of its block into the rows shown, from the one of `range` on. The result's `skipped` lists the rows left out, as runs `[first, last]`; the same list given as `skip` (of the operation, or of the patch) is used instead of the filter's. For a `paste` the list reaches 1,000 shown rows past where its block ends, not to the end of the sheet: in a room, more rows than that deleted from under a paste that is still on its way could bring it onto a hidden row. `clear` with `hidden: true` and a `paste` with `moved` or `kept` (cells cut) take every row; such a paste, and `merge`, are refused where they would drop what a hidden row holds, and a `paste` that goes around hidden rows where that would take it over cells below the filter's range that hold something. `deleteRows` takes every row it names, hidden or not.

**Merged cells.** `merge` of `xlsx.sheetOp` keeps one value of each block it makes, the first one row by row, and puts it into the block's first cell. The result's `dropped` says how many others went (absent: none).

**Conditional formats.** The rows of `xlsx.block` (`BlockOut.rows`, each a `RowOut`) carry what the sheet's conditional formats make of them in `cf`: runs `[c0, c1, look]` of columns, in order, apart from the cells, so that empty cells and rows that hold nothing have them too. A `CondLook` is laid over the cell's own format: `css` (the properties the rules set), `text` and `color` (when a rule's number format changes what is written), `bar` (`from` and `to` as parts of the cell's width, `color`, `fade`, `border`, `axis`), `icon` (`set`, the index `i` of the drawing in the set, `level` of `of`) and `hide` (a bar or an icon that stands for the value). `BlockOut.cond: true` says the sheet has rules: an edit anywhere in the workbook may change how its rows look, so the blocks in hand are to be asked for again after one. A rule may read another sheet that is not read yet, or formulas the file gives no value for: `xlsx.block` then answers at once without that rule's looks, reads what the rule can reach, and says so with another progress. With `xlsx.block(sheet, r0, r1, true)` it waits for them instead, as print and the PDF / SVG pages do. `xlsx:progress` has `restyled: true` when blocks asked for before it are stale: a sheet with rules is all read (a rule may need its whole range), or what a rule waited for is in.

**Refused edits.** `xlsx.set`, `xlsx.replace` and `xlsx.sheetOp` reject with an `Error` whose `message` says why, and change nothing, when a protected sheet forbids the edit, and when the edit would cut through a structure of the sheet that is one thing over several cells:

- an array formula entered over a range: its cells are written or cleared all together or not at all (typed or pasted over whole, it is gone and its cells are ordinary ones), never sorted or merged, and rows or columns are inserted and deleted around it, or delete all of it;
- a table: its cells are not merged;
- a PivotTable can be read and not edited or removed: its cells are not written, cleared, merged or sorted, and rows or columns are not inserted through it or deleted from it, also when the edit covers all of it (rows and columns inserted or deleted before it move it; deleting its sheet works).

Where one of the cells of an edit is refused, the whole call is. `xlsx.replace` is many small edits: it passes over the results of array formulas entered over a range and the cells of PivotTables, as it passes over formulas, and replaces elsewhere (not over the cells a dynamic formula spills into: a replace there writes into the spill and blocks it). `xlsx.vet(sheet, ops)` rejects as `xlsx.sheetOp` would for the first of `ops` it would refuse, and changes nothing: for an edit made of several operations. Each of them is checked against the sheet as it is, not as it would be after the ones before it in the list: a list whose later operations only apply once an earlier one has moved things can be refused (`sheetOp` checks each again when it is applied). Formats, column widths and row heights are not refused for this.

### Reading font files

The same entry reads font files without a browser: glyph widths, kerning, ligatures and line metrics come from the file's own tables, so a text is as wide in every browser, in a worker and on a server. Nothing is drawn and no DOM is used. This is what a layout with the same line breaks everywhere, and PDF output, are built on; the viewer itself still leaves text layout to the browser.

```ts
import { DocumentClient, FontBook, Font, layoutText, subsetFont, toUnicodeCMap, cssFont } from '@p10node/office-engine/core'

// the list DocViewer's `fonts` takes; files are fetched and read when text first asks for them
const fonts = [
  { family: 'Carlito', src: '/fonts/Carlito-Regular.ttf' },
  { family: 'Carlito', src: '/fonts/Carlito-Bold.ttf', weight: 700 },
]

// in the worker of a document (or of none: `new Engine(emit)` on a server)
await doc.call('fonts.set', fonts)
const [m] = await doc.call('fonts.measure', [{ text: 'Total: 1,234.50', font: cssFont('Calibri')!, size: 11, weight: 700 }])
m.width                                  // in the unit of `size`
m.ascent; m.descent; m.lineGap           // of the first font of the list that has a file
m.exact                                  // true: what a browser sets for this text in these files
m.unsure                                 // why not: see below
doc.on('font:error', ({ family, message }) => {})   // a file that could not be fetched or read

// the same without a worker; `pieces` then carry the glyphs
const book = new FontBook(fonts, { fetch: (url) => readFile(url) })
const measured = await book.measure({ text: 'office', font: 'Carlito', size: 11 })
measured.pieces[0].run                   // { glyphs, advances, dx, dy, clusters, width, exact… } in font units

// one file
const font = await Font.open(bytes)      // TTF, OTF, WOFF, WOFF2; Font.open(bytes, 1): the second font of a TTC
font.unitsPerEm; font.names.family; font.weight; font.italic; font.metrics
font.lineMetrics()                       // { ascent, descent, lineGap } as browsers take `line-height: normal`
font.lineMetrics('word')                 // as Word spaces single lines (the OS/2 Windows values)
const run = layoutText(font, 'AV office', { kerning: true, ligatures: true })

// a subset to embed, and the text of its glyphs for a PDF
const sub = subsetFont(font, run.glyphs)  // { bytes (a TTF / OTF of its own), glyphs: Map(old → new), cff? }
toUnicodeCMap(run.glyphs.map((g, i) => [sub.glyphs.get(g)!, 'AV office'.slice(run.clusters[i], run.clusters[i + 1])]))
```

- **Which file**: as a browser chooses among `@font-face` rules. The families of the font list in order (`cssFont('Calibri')` names Carlito after Calibri), in a family the nearest style and then the nearest weight, `unicodeRange` respected, and each character in the first file that has a glyph for it.
- **What is applied**: the character map, glyph widths, pair kerning (GPOS pair adjustments, else the `kern` table), single, multiple and ligature substitutions of the features browsers apply to plain text (`liga`, `clig`, `ccmp`, `locl`, `rlig`, `calt`, `rclt`). A letter and its combining marks (decomposed text, NFD) are set in the font's composed glyph when it has one, and a composed glyph that the font's rules would take apart into a letter and its accent is kept (marks are not placed here); `clusters` stay indices into the text given. Text is cut where its script changes, as browsers do before shaping. `kerning: false` and `ligatures: false` turn the two off, as Word has them unless a document asks; `letterSpacing` turns ligatures off, as in CSS.
- **Never exact by accident**: `exact` is false, with the reason in `unsure` (`inexact` on a run), wherever the result is not what a browser's shaping gives:

| Reason      | Meaning                                                                                               |
| ----------- | ----------------------------------------------------------------------------------------------------- |
| `font`      | no declared file serves the text: its width is 0, to be measured some other way                       |
| `missing`   | a character no file of the list has a glyph for                                                       |
| `shaping`   | text that needs a shaping engine (Arabic, Hebrew, Indic scripts, Thai, combining marks that do not compose, emoji sequences) and no shaper |
| `features`  | the font has a rule for these glyphs that is not applied (contextual forms, mark placement, Apple's `morx` / `kerx` / `trak` tables) |
| `kerning`   | the font's kerning is in a table of a kind that is not read                                           |
| `synthetic` | bold or italic text served by a regular file: the browser thickens or slants it itself               |
| `variable`  | a variable font asked for at another weight than its tables give widths for                           |

- **Shaping**: the library ships no shaping engine. A host can pass one, for example HarfBuzz compiled to WebAssembly: `new FontBook(fonts, { shaper })`, `layoutText(font, text, { shaper })`, or `engine.shaper = shaper` before `fonts.set` on an engine that runs where its host does (a function does not cross to a worker). It is called for the text that needs it, with the font as a bare TTF / OTF (`font.sfnt()`):

```ts
const shaper: Shaper = {
  // text of one script and direction → glyphs in the order they are drawn, lengths in font units
  shape: (fontBytes, text, { script, direction, features }) => [{ glyph, advance, dx, dy, cluster }],
}
```

- **Subsets**: `subsetFont` keeps the glyphs given and what they are made of, renumbered from 0 (glyph 0 stays), with a character map for the `chars` passed as a third argument. TrueType outlines are copied; PostScript ones (CFF, also CID-keyed) keep their charstrings and subroutines, and come as an OTF and as the bare CFF table (`cff`) a PDF embeds. `font.embeddable` is false for a font whose license forbids embedding.
- **Limits**: `FONT_LIMITS` (a file of 64 MB, 128 MB unpacked, 2,000,000 layout records). A file that is not a font, is damaged or is past a limit throws a `FontError` that says which. Not read: fonts embedded in a document, CFF2 outlines, the other instances of a variable font, bitmap and color glyphs. WOFF2 needs a runtime whose `DecompressionStream` unpacks Brotli: Node 26, Bun 1.4 and Firefox 157 do, Chromium 156 does not. There a WOFF2 file is refused with a `FontError` that says so (`font:error`, `onError`) and its text goes to the next font of the list, so declare TTF, OTF or WOFF files for text that has to be measured in Chrome.

### PDF output

A presentation, a document or a workbook is written as a PDF file by the library itself: no browser, no print dialog, no dependency, in the worker or on a server (`new Engine(emit)`). Its text is set in the font files of `fonts.set` and embedded as subsets, with the text of their glyphs, so it can be selected, copied and searched. Files that open as one of them (DOC, RTF, ODT, Pages, Markdown, HTML, text, source code, diagrams, mail; XLS, ODS, Numbers, CSV; PPT, ODP, Keynote, Visio) are written the same way.

```ts
await doc.call('fonts.set', fonts)                     // the files text is set in (see "Reading font files")
const pdf = await doc.call('pdf')                      // a Blob, application/pdf: every slide but the hidden ones
await doc.call('pdf', { slides: [0, 2], title: 'Q3' }) // these slides; hidden ones only with `hidden: true`, even when named
// its properties: title, author, subject, keywords, lang. What is not given is what the file says of itself
await doc.call('pdf', { author: 'Accounts', lang: 'de-DE' })
await doc.call('pdf', { tagged: false })               // a document without the structure screen readers are told (smaller)
await doc.call('pdf', { notes: true })                 // notes pages after the slides ('only': instead of them)
await doc.call('pdf', { pages: [0, 1] })               // a document: these pages (from 0); a page it does not have is a RangeError
await doc.call('pdf', { timeZone: 'Europe/Berlin' })   // the zone the file's dates are written in (default the process's own); an unknown one is a RangeError
doc.on('warning', ({ text }) => {})                    // what could not be drawn as it is, once each
const svg = await doc.call('pptx.svg', 0)              // a slide as an SVG picture, drawn as the PDF draws it
// a workbook: every sheet shown (default), 'active', or a list; hidden ones only with `hidden: true`
await doc.call('pdf', { sheets: [0, 2], pages: [0, 1] }) // `pages`: by their place among all the sheets' pages, from 0
const page = await doc.call('xlsx.svg', 0, 1)          // the second page of sheet 0 (printed alone) as an SVG picture
// (`shown: { decimal: ',', group: '.', date: 'dd.mm.yyyy' }`: a workbook's numbers and dates as that reader sees them)
// in a browser: the pages to paint or print (the first 1,000 of `total`), or the PDF file when the font files serve all
// the text. Edits wait until it has answered; `doc.call('pages.cancel')` makes it fail at its next pages
const out = await doc.call('pages.svg', { sheets: [0], pdf: true })

// without a document: pages of drawing commands, and the backends that paint them
import { slidePage, slideShare, notesPage, writePdf, pageToSvg, svgItems, FontBook } from '@p10node/office-engine/core'
const page = await slidePage(slideModel, { fonts: new FontBook(fonts), part: async (name) => bytesOf(name) })
// (the slides of one file: pass them one `share: slideShare()`, so a picture's shadow is worked out once for all of them)
const bytes = await writePdf([page], { title: 'Deck', onWarning: console.warn })
// a document: read once by a DocxDocument, laid out as pages
const pages = await docxPages(await readDocx(docxDocument), { fonts: new FontBook(fonts), part: async (name) => bytesOf(name) })
```

- **Pages**: a slide is a page at the slide's size; shapes, preset and custom outlines, solid, gradient, picture (stretched or tiled) and pattern fills (a pattern as the mix of its two colors, by how much each covers: its dots are too fine to draw), outlines with their dashes and line ends (triangle, stealth, diamond, oval, open arrow, in their three sizes), shadows (the file's own or its theme's), flips and rotation (of groups too), pictures with their crop, shape and transparency (their recoloring in a PNG, GIF or JPEG, of a JPEG all but one color made transparent or another one, with a warning; an SVG picture none), tables (rows grow to their text), charts (the viewer's chart, as shapes and text) and text boxes are placed as the viewer places them. A tiled picture is a drawing command per tile: past 4,096 tiles in a shape, 16,384 on a slide or 262,144 in a file it is stretched over its shape, with a warning. One page of the outline per slide title.
- **Text**: lines broken, aligned and spaced as the viewer's CSS does (`pre-wrap`, a unitless `line-height`), bullets in their hanging indent, columns, underline, strikethrough, highlight, superscript and subscript, links (to addresses, and to other slides as links between pages), vertical text. Text that shrinks to fit its shape (`normAutofit`) is shrunk further when it still overflows in the fonts given, as LibreOffice does (the viewer shows it at the file's own scale); a shape that grows to its text (`spAutoFit`) grows when the text needs more room. Characters that only control the text (direction marks, joiners, variation selectors, soft hyphens) are not drawn and take no room, whatever the font has for them. Characters that no file of a text's own font list has (signs, emoji, letters of another script) are set in another declared file that has them: the font Word takes for them where it is declared, else the first that has them, one font for the characters missing in a word where one has them all. Text in a font of which no file is declared is set in Helvetica (the PDF's own font, Windows-1252 characters only; words with other letters go to a declared file that has them) and a warning names the font; a character no file has is a question mark (every declared file is read to find that out). So a server should declare its font files: Carlito, Caladea and Liberation stand in for Calibri, Cambria, Arial and Times New Roman.
- **Shadows**: an outer shadow is drawn under its shape, moved, scaled and as transparent as the file says; its blur as rings that fade outwards (a PDF has no blur). A picture with transparent pixels casts the shadow of what it shows (its alpha, blurred, as a small picture of its own), an opaque one that of its frame (both cut to the picture's shape). A shape with no fill casts the shadow of its text too (which is copied out of the file once). A glow is drawn the same way, as rings around the outline. A group's shadow and glow are one for all it holds, letters of text boxes with no fill included: in a glow with rings, in a shadow as they are, paler the wider its blur. The viewer draws them with CSS `drop-shadow`.
- **Notes pages** (`notes`): the slide smaller at the top of a page of the presentation's notes size (7.5 × 10 in by default), framed, its notes under it in 12 pt, as PowerPoint's default notes master places them. After the slides they add no bookmarks to the outline (each slide's title goes to its slide); written instead of the slides, the bookmarks go to them.
- **Sheets**: printed as Excel prints them. The cells are the sheet's print areas (each on pages of its own), else the cells it uses (values, fills and borders, merged cells, pictures and charts, and the columns text runs on over). The page setup is the sheet's: paper size and orientation, margins, the scale or the pages to fit it to (the largest whole percent, manual breaks then left out), the rows and columns repeated on each page, manual page breaks, the page order, centring, gridlines and row and column headings when asked, black and white (no fills; text, borders and gridlines black; pictures and charts stay in colour), and what a cell error prints (as it is, nothing, `--` or `#N/A`). A cell's hyperlink (the file's, or its `HYPERLINK` formula, whose address may be computed) is a link: to an `http`, `https`, `mailto` or `tel` address, or to the page that prints the target cell, when that page is written. The header and footer have their left, centre and right parts, fonts and fields (`&P`, `&N`, `&D`, `&T`, `&A`, `&F`; `&D` and `&T` in the `timeZone` asked for, else the process's own), a first and even page's own; pages are numbered through the sheets written, and a sheet that sets its first page's number starts there. Cells are drawn as the grid draws them: the formatted values (a General number gives up decimals to fit, then shows ###, as does a number of another format), fills, borders (thin to thick, double, dashed, dotted, diagonal; where two cells give the edge between them a border each, the heavier one is drawn, the right or lower cell's when they weigh the same), merged cells, alignment and indent, wrapped, shrunk, turned and stacked text, and text running over the empty cells beside it, on to the next page. Pictures and charts are placed by their cells and split where a page ends. One page of the outline per sheet. A row that gives no height grows to show its wrapped and turned text (up to 409 pt), as the grid does (no merged cell counts for wrapped text, only one merged over several rows is left out for turned text, and a sheet whose default row height was set by hand, `<sheetFormatPr customHeight>`, is not fitted to wrapped text), and a cell that does not wrap is one line, its line breaks not shown. Conditional formats are drawn as the grid draws them (black and white leaves their bars and icons out). Shapes, text boxes and sparklines are drawn as on screen. Not drawn: comments, pictures in headers and footers.
- **Sheet limits**: at most 10,000 pages (`MAX_PAGES`) and 3 million drawing items held together (`MAX_ITEMS`, `maxItems` of `SheetDrawOptions`; a text counts one more for each 12 glyphs): ordinary cells make some 700 items a page, so about 4,000 pages pass. The pages after the first limit reached are left out, with a warning (the pages kept say in `&N` how many are written, not how many were planned). The cells of one page hold at most 250,000 items (`MAX_PAGE_ITEMS`, `maxPageItems`: some 20,000 cells with a fill, borders and text, five times what a legible page has): the cells past them are left out of that page, with a warning. Repeated rows (columns) that take more than half of a page are cut to the first that fit, with a warning: Excel refuses to print them. A part of a header or footer is cut to 2,000 characters, with a warning. Chart sheets are not printed.
- **Fonts' licenses**: a font that may not be embedded, or only as bitmaps, has its text set in Helvetica with a warning; one that may not be subset is embedded whole (but a CJK font keyed by CID, whose glyphs are not its characters, is set in Helvetica too). A damaged font file falls back the same way and the rest of the file is written.
- **Pictures**: JPEG copied as it is (one in other colors than its own, `recolor` of its `ImageData`, with a function that gives them), PNG and GIF with their transparency (as a soft mask), SVG as shapes and text. EMF, WMF, TIFF, BMP and WebP are left out with a warning. A JPEG's EXIF turn is not applied, as Office does not apply it; for a Markdown or HTML file and a mail it is (`turnPhotos` of `writePdf`). A picture is unpacked to at most 64 million pixels, an SVG picture draws at most 100,000 elements and 1,000,000 path segments (counted as drawn, references included); one past them, or one that cannot be read, is left out with a warning.
- **Properties**: a DOCX, XLSX or PPTX file's title, author, subject, keywords and language (`docProps/core.xml`, or what a converted file kept of them) are the PDF's; an option of `pdf` wins over the file. A Word file that names no language there has its default text language. `fallbackTitle` is used when neither gives a title (the converter passes the file's name). With a title, readers show it in the window's title bar. Nothing is added that the file or the call does not say; `Producer` is `office-engine` and the creation date is the time of writing.
- **Structure**: a document's PDF is tagged (headings, lists, tables with header cells, figures with their alternative texts, links, notes; headers, footers and decoration marked as artifacts) unless `tagged: false`, or the host writes the file with `engine.pdfBackend`. A tagged file keeps its structure elements in object streams and has a cross-reference stream. `pages` returns pages without structure. Presentations and workbooks are not tagged.
- **The file**: PDF 1.7, streams packed with the runtime's `CompressionStream`, fonts embedded as subsets with a `ToUnicode` map, links as link annotations, an outline. Pages can carry nested bookmarks (`Page.outline`: `{ title, level, y }`, as a document's headings will) and links to other pages (a link item's `dest: { page, y }`).
- **Pages a browser paints** (`pages.svg`, the options of `pdf` and `pdf: boolean`): `{ pages: { w, h, svg }[], fonts, platform, total }`. Each page is an SVG picture to set inline in a page. Its text is written word by word, a phrase as one element where its spaces are the font's, right-to-left words with their `direction`, for the browser to shape; what most texts of a page share is said on its `<svg>`; a link to an address is an `<a>`. Text in a font file is written in the family named for it in `fonts` (`{ family, bytes, weight, italic }`): add each with the `FontFace` API to the document that paints the pages. Text no file serves is measured by the engine's canvas and keeps its characters and font list (`platform`: the families asked for); an engine with no canvas (a server) sets it in Helvetica. With `pdf: true` the answer is `{ pdf: Blob }` instead when every text is in a font file that can be embedded and needs no shaping engine. The pictures hold the first 1,000 pages at most, fewer when they would hold more than 1.5 million drawing items; `total` is how many there are. A workbook's pages are drawn ten at a time, between which `pages.cancel` is heard. Documents have no text of the platform: what no file of its font list has is set as in their PDF, above.
- **A backend of your own**: the pages `pdf` writes, as plain objects that cross to the main thread (`doc.call('pages', opts)`: text items name their font by an index into `fonts`, each font file given once), for a canvas, a PDF library of your own or a raster renderer; `fromPortable` reads them back as pages `writePdf` and `pageToSvg` take. On an engine that runs where its host does (a server), `engine.pdfBackend = (pages, info) => bytes` writes the file of `pdf` instead of the library's writer, as `engine.readFont` reads its font files.

```ts
import { fromPortable, pageToSvg } from '@p10node/office-engine/core'
const { pages, fonts } = await doc.call('pages', { slides: [0] }) // fonts: [{ family, postScript, weight, italic, unitsPerEm, bytes }]
const svg = pageToSvg((await fromPortable({ pages, fonts }))[0])

engine.pdfBackend = async (pages, info) => myPdfLibrary.write(pages, info.title) // Uint8Array or Blob
```

- **Not yet**: the smaller text rectangle many preset shapes have (text takes the shape's whole box), pattern fills as patterns (their two colors mixed as much as the pattern covers them), soft edges, reflections and inner shadows, 3-D effects, text effects (WordArt outlines, text shadows), SmartArt without a saved drawing, and OLE objects (drawn from their fallback picture where the file has one), shape-level links, comments.

**Documents** are laid out by the library, not by the browser (#30's `exact` layout, used for the PDF only: the view still lays its text out with the DOM), so pages break in the same places on every machine with the same fonts:

- **Lines**: runs measured in the font files (no kerning or ligatures, as Word sets text), broken at spaces, after hyphens and dashes (not after a slash, as in Word), at soft hyphens (a hyphen is drawn there) and zero-width spaces, and around ideographs (no line starts with closing CJK punctuation; Korean words are whole), long words cut. East Asian text as Word sets it: the height its fonts give a line, the line grid of a section (`w:docGrid`), the gaps beside Latin letters and digits, full lines of justified and distributed text. Tab stops (left, center, right, decimal, absolute position tabs) with their leaders, a decimal one on the decimal symbol of the document (`w:decimalSymbol`, else that of its language; in a table cell also without a tab before the number, where it is the first stop), the hanging indent as a stop, default stops every half inch; text at a right, center or decimal stop past the right indent or in the page's margin stays on its line (not in a right-to-left paragraph). Indents, alignment, justification (a line ending in a line break is stretched, as in Word, unless the document says not to: `w:doNotExpandShiftReturn`), line spacing from the fonts' Windows metrics: single, multiples, exact and at least. Between two paragraphs is the larger of their two spaces; *Don't add space between paragraphs of the same style* looks past the edges of table cells, as in Word: the last paragraph of one cell and the first of the next are beside each other, and a row ends with a mark in the document's default style. List markers (as in Word one makes room above the text only, and a line spacing is a multiple of the text's height without it, or of the whole line where the item has no text; a bullet of Symbol or Wingdings is that font's glyph where its file is given, and as high as Symbol's without it), superscript and subscript, small capitals, character spacing, highlight, underline kinds, strikethrough (both under the spaces that end a line only where the document asks for it: `w:ulTrailSpace`), tracked changes as the view shows them, colored code blocks, links. Right-to-left text: the directions of a paragraph are resolved by the Unicode bidirectional algorithm (UAX #9, pairs of brackets included; explicit embeddings, overrides and isolates are not followed), brackets and the like are mirrored, numbers and Latin words keep their order inside Hebrew or Arabic text; without a shaper, Arabic, Syriac and N'Ko letters are joined by the font's `isol`, `init`, `medi` and `fina` forms and its ligatures; a ligature of right-to-left letters (lam-alef) is written so that its letters are copied and searched in their order; and in a right-to-left paragraph (`w:bidi`) the alignment and the indents are those of its direction (`left` is the leading, right edge) and its tab stops are counted from the right. The columns of a right-to-left table (`w:bidiVisual`) stand from the right, with its lines, margins, alignment and indent mirrored.
- **Pages**: paragraphs are cut between lines and tables between rows, or inside a row between its lines unless it may not be split, header rows repeated. Each cell of a row that is cut, a cell merged over rows and a table inside a cell goes on from its own last line that fitted, so nothing of them is lost; a row that may not be split and is higher than a page starts a page and goes on like any other. In a row of exact height, what does not fit is clipped, as Word clips it. Widow and orphan control, keep with next, keep lines together, page breaks (*Page break before* on the first paragraph of a cell: its row begins a page). Sections with their page size, margins, text columns (balanced before a continuous break, by the same rules for lines that stay together; not in a document from before Word 2013 that turns this off, `w:noColumnBalance`), headers and footers (first page, even and odd pages, inherited from the section before), page number format and restart, footnote and endnote numbering by section and page, page borders and vertical alignment. A header taller than its margin pushes the text down.
- **Fields** are worked out where they land: `PAGE`, `NUMPAGES`, `SECTIONPAGES`, `SECTION`, formulas and `IF` around them, `STYLEREF` (see [features](features.md)), `PAGEREF` (a table of contents' page numbers; its links go to the headings), `DATE` and `TIME` with their pictures (in the `timeZone` asked for, else the process's own). A second pass shows the page count and references. A field the file never ends (a `begin` without its `end`) is not worked out: its text and all the text after it are written as they stand.
- **Notes and floats**: footnotes at the foot of their page below a separator (one that does not fit a page goes on at the foot of the next), endnotes after the text. Floating pictures, text boxes, charts and shapes placed by their page, margin, column or paragraph, text going around them (square, tight, top and bottom) or not (behind, in front). WordArt watermarks of headers. Bookmarks are link targets, headings (outline levels) the PDF's outline.
- **Not yet**: what only a shaping engine does (without one, Arabic vowel marks are not placed on their letters and a font's contextual rules are not applied; the warning says so), automatic hyphenation, the character cells of an East Asian grid (`snapToChars`) and vertical text, drop caps and frames, line numbers, footnotes in text columns (they span the first column), groups of shapes and SmartArt, equations as built formulas (their text is drawn), EMF and WMF pictures, comments.

## Standalone packages

Diagrams and Markdown without the viewer (no DOM needed, no dependency): [`@p10node/diagram`](../packages/diagram), [`@p10node/mermaid`](../packages/mermaid), [`@p10node/plantuml`](../packages/plantuml), [`@p10node/graphviz`](../packages/graphviz), [`@p10node/markdown`](../packages/markdown).

```ts
import { render, renderPage } from '@p10node/diagram'
const { svg, width, height } = render('sequenceDiagram\n  Ann->>Ben: hi') // language detected
renderPage() // <pre class="mermaid">, <code class="language-dot">… of the page become drawings

import { render as markdown } from '@p10node/markdown'
el.innerHTML = markdown(text) // safe HTML; ```mermaid / ```plantuml / ```dot drawn, $…$ / $$…$$ math as MathML
el.innerHTML = markdown(text, { highlight: true }) // and code blocks colored: <span class="hl-keyword">…
```

## CSP

The default worker is an inline blob → requires `worker-src blob:`. If that's not allowed, host `dist/office-engine.worker.js` (exported as `@p10node/office-engine/worker`) on the same origin:

```tsx
<DocViewer src={src} worker={() => new Worker('/static/office-engine.worker.js', { type: 'module' })} />
```

## Links in documents

Links from a document (DOCX text and pictures, PPTX text) are clickable in view mode when their address is absolute with a safe scheme: `http(s)`, `mailto`, `tel`, `sms`, `ftp(s)`. They open in a new tab with `rel="noreferrer noopener"`. A link to a place in the document (`#bookmark`, a table of contents entry, `#heading` in a Markdown or HTML file) scrolls the viewer there; the address of the host page is not changed. A relative target (`/path`, `page.html`, `?query`, `//host/path`, `#/route`) would be read against the host application's address, so it is not a link: the text stays, and its address shows on hover. The host has no setting to follow such targets. `javascript:`, `data:`, `vbscript:`, `file:`… are not links either. The same holds in what Print and *Download as* PDF and web page give, and in the PDF the library writes itself.

The file itself keeps its links unchanged. The text formats of *Download as* (Markdown, HTML), and a Markdown or HTML file when it is saved, keep relative targets too: they are links between files, read against the folder the file is kept in.

A name taken from a file (an attachment's, the file's own in the title, a download's) is shown and saved without the Unicode characters that change the direction of text.
