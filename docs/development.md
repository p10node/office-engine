# Development

```bash
bun install
bun run dev          # playground http://localhost:5173 (drag & drop, URL, samples)
bun run collab       # collaboration hub for the playground's "Share live" (port 8787)
bun test             # core tests on fixtures
bun run test:e2e     # browser tests (headless Chromium: bunx playwright install chromium; needs large-deck.pptx, see fixtures.py)
bun run build        # dist/: ESM lib + office-engine.embed.js + .d.ts
bun run build:packages  # packages/*/dist: the standalone SDK packages (@p10node/diagram, mermaid, plantuml, graphviz, markdown, convert)
python3 -m venv .venv && .venv/bin/pip install python-docx openpyxl python-pptx Pillow
.venv/bin/python scripts/fixtures.py --large   # generate samples + heavy files (--large-deck: only the deck the browser tests need)
bun scripts/iwork-samples.ts                   # sample.pages / .key / .numbers (built by test/iwork-builder.ts)
bun scripts/visio-samples.ts                   # sample.vsdx (built by test/visio-builder.ts)
bun scripts/pdf-sample.ts                      # sample.pdf (built by test/pdf-builder.ts)
bun scripts/mail-samples.ts                    # sample.eml / sample.msg (built by test/mail-builder.ts)
bun scripts/legacy-samples/doc.ts              # .doc / .ppt / .rtf test fixtures and samples (also ppt.ts, rtf.ts; .xls / .odt / .ods / .odp from the *.py scripts: see scripts/legacy-samples/*.md)
bun run screenshots  # README screenshots -> docs/screenshots/ (headless Chromium)
bun run gifs         # README GIFs (300k-row sheet opening, collaboration) -> docs/screenshots/*.gif (headless Chromium + ffmpeg)
```

## Architecture

```
main thread                                   worker
───────────                                   ──────
DocViewer ─ useDocument ─ DocumentClient ⇄ RPC ⇄ Engine
  ├ DocxView  (measure → paginate → virtual pages)     ├ ByteSource (Blob slice | HTTP Range + LRU)
  ├ XlsxView  (Axis prefix-sum, 2D virtual grid)       ├ ZipArchive (central dir, inflate on demand)
  └ PptxView  (virtual slides + thumbs)                ├ SaxParser / TreeBuilder (streaming)
                                                       └ DocxDocument | XlsxWorkbook | PptxPresentation
```

```
src/core     parsers, DOM-free (runs in worker / Bun)
  crypto     password-protected OOXML: SHA, HMAC and AES decryption, and the two descriptors of [MS-OFFCRYPTO] (no crypto.subtle: it is missing on http://)
  legacy     .doc / .xls / .ppt (compound file reader + converters), .rtf, OpenDocument → DOCX / XLSX / PPTX;
             odf/odt-record.ts + odt-write*.ts write an edited .odt back (`nativeOdf`)
  iwork      Pages / Keynote / Numbers → DOCX / PPTX / XLSX
  visio      Visio drawings (.vsdx) → PPTX
  mail       e-mail messages (.eml, .emlx, .msg, .oft) → DOCX (MIME, Outlook's MAPI properties, compressed RTF)
  math       TeX math: `$…$` / `$$…$$` in Markdown, TeX → MathML (views, web pages) and → OMML (Word file)
  font       font files read for layout: glyph widths, kerning, ligatures, line metrics, subsets (no DOM)
src/react    view components
src/embed.ts mount() + <office-viewer>
src/collab   real-time collaboration (hub, session, per-format adapters)
```

### Font files

`src/core/font` reads font files without a DOM (`container.ts`: TTF, OTF, TTC, WOFF, WOFF2; `font.ts`: character map, widths, metrics; `layout.ts`: GSUB, GPOS, kern; `text.ts`: a run of text as glyphs; `book.ts`: which declared file serves a text; `subset.ts`: subsets and ToUnicode). What it does not apply (contextual rules, marks, Apple's tables, scripts that need shaping) it detects, and says so in `exact`: nothing passes for exact that a shaping engine would set differently. Unit tests (`test/font-read.test.ts`) use fonts written by `test/font-tables.ts`; `e2e/font-read.spec.ts` checks the widths against the browser's own layout. On real fonts, which the repository does not hold, it is checked by hand against HarfBuzz:

```sh
bun scripts/font-check.ts /usr/share/fonts/truetype/*/*.ttf "/System/Library/Fonts/Helvetica.ttc#1"   # needs hb-shape and hb-view
```

### Password-protected files

`src/core/crypto` decrypts them: `sha.ts` and `aes.ts` are the primitives (`test/crypto.test.ts`: the published vectors of FIPS 180-4, FIPS 197, SP 800-38A and RFC 2202 / 4231), `office.ts` reads the descriptor, bounds what it asks for and tells a wrong password from a damaged file (`test/encrypted.test.ts`). `test/encrypt.ts` writes encrypted files for the tests with node:crypto. Having the same author as the reader it could share a misreading of the specification, so `test/fixtures/encrypted` has files other programs wrote. After a change to either, check them against [msoffcrypto-tool](https://github.com/nolze/msoffcrypto-tool) both ways, in a virtual environment outside the repository. Version 6.1.2 cannot open agile files with 192-bit keys, or with SHA-1 and 256-bit keys: it neither cuts the package key to its size nor pads a hash that is shorter than the key.

### DOCX pages

`DocxView` measures the blocks off screen in time slices (`src/react/docx/measure.ts`: a block's height, where a paragraph's lines and a table's rows are), `paginate()` cuts them into pages (`paginate.ts`: pure, lines and rows given, keep rules; unit tests in `test/docx-paginate.test.ts`) and only the pages in view render. The browser breaks the lines; the offset each line starts at is read (`lineStarts`) only for the paragraphs a page in view or an edit cuts. A paragraph split across pages renders as one element per part, each with the paragraph's `data-pa` address and the offsets it holds (`data-from`, `data-to`): `paraEl()` / `posFromDom()` / `domFromPos()` in `src/react/edit/input.ts` map DOM places to paragraph offsets over the parts, so the caret, selections, find and comments need nothing else. Header rows repeated on the following pages of a table are copies without an address (`.de-head-copy`).

A document longer than a browser lets a box scroll (12,000,000 px) is scrolled through `ScrollMap` (`src/react/docx/longscroll.ts`, unit tests in `test/docx-longscroll.test.ts`): the place shown is the scroll position plus an offset the pages are drawn by. A step of the reader or of the browser leaves the offset alone, so the browser moves the pages by itself; a jump of the scrollbar's thumb sets it; at rest the box is put where its thumb belongs, pages and scroll position in one frame.

## Browser tests

`e2e/*.spec.ts` drive a fixture app (`e2e/app`, served by Vite with `vite.e2e.config.ts`) in headless Chromium through `playwright-core`, one browser and server per file (`e2e/harness.ts`).
The app reads `DocViewer` props from the query string (`?src=samples/sample.docx&editable=1&allowDownload=0&onSave=1…`) and records callbacks in `window.__events`; saved files are re-opened with the engine to check what was written.

In CI they run as sixteen jobs side by side (`.github/workflows/ci.yml`; with the other four that is what GitHub runs at once for a free account): `bun test --shard=k/16 --timings=e2e/timings.json` deals the spec files out so that each job has about the same share of the time, a file measured as slow alone if need be. `e2e/timings.json` holds how long each file took, in milliseconds. A file it does not name still runs; the shares are only less even. When they have drifted (one job much longer than the others), write the file anew with `bun run test:e2e --timings=e2e/timings.json --update-timings`. A spec file that takes several minutes by itself is the least a job can take: split it. The unit tests run the same way, as three jobs by `test/timings.json` (`bun test --timings=test/timings.json --update-timings`).

| Spec                       | Covers                                                                                                                                   |
|----------------------------|------------------------------------------------------------------------------------------------------------------------------------------|
| `viewer.spec.ts`           | rendering of the 3 formats, outline, zoom, sheet tabs, thumbnails, slideshow, props, errors                                              |
| `legacy.spec.ts`           | .doc / .xls / .ppt / .rtf / OpenDocument samples: converted, shown, edited, saved as OOXML                                               |
| `odt-save.spec.ts`         | .odt edited and saved as .odt (`nativeOdf`): the bytes, File menu, a room joined later                                                   |
| `docx.spec.ts`             | typing, formatting, styles, lists, colors, fonts, links, tables, images, find & replace, undo                                            |
| `docx-page.spec.ts`        | page setup: size, orientation, margins, columns; refused values; numbers typed in a locale                                               |
| `docx-split.spec.ts`       | paragraphs and tables split across pages: layout, caret, editing, header rows                                                            |
| `docx-longscroll.spec.ts`  | a document past the scroll cap: wheel, Page Down, the caret, the last page by steps, the box at rest, zoom                               |
| `docx-zoom-place.spec.ts`  | the place read stays through another zoom: heading, middle, caret, the fit of another width                                              |
| `docx-measure-hidden.spec.ts` | the pages of a document loaded or changed while its viewer is hidden, scaled or zoomed                                                |
| `docx-hf.spec.ts`          | headers and footers: page numbers, text, different first page, saved and undone                                                          |
| `docx-count-notes.spec.ts` | the words of text boxes, notes and the selection in the status line, the numbers of headings in the outline                              |
| `docx-tall-header.spec.ts` | headers and footers taller than their margin: the text clears them, by page kind and section, after a change, exact margins              |
| `docx-wordart.spec.ts`     | text watermarks and WordArt: place, turn, color, behind the text, by section, in the line, saved                                         |
| `docx-table.spec.ts`       | table editing: cell selection, merges, colors, borders, alignment, column widths                                                         |
| `docx-tabs.spec.ts`        | tab stops: left / center / right / decimal, leaders, stops of a style, absolute position tabs, typing, HTML export                       |
| `docx-track.spec.ts`       | tracked changes: shown, accepted, rejected, typed while tracking                                                                         |
| `docx-qa2.spec.ts`         | Word editor regressions (QA 2): typing across pages, lists, links, clipboard, tables, find, print                                        |
| `docx-qa3.spec.ts`         | Word editor regressions (QA 3): text boxes anchored in a paragraph, Tab in a list that defines one level                                 |
| `xlsx.spec.ts`             | values, formulas, merges (all / across / down / unmerge), formats, rows / columns, sheets, freeze                                        |
| `xlsx-qa3.spec.ts`         | spreadsheet regressions (QA 3): whole columns / rows next to merged cells, header menus, Undo state, deleting a sheet                    |
| `pptx.spec.ts`             | text, shapes (insert, move, fill, arrange, rotate, duplicate, delete), images, slides, present                                           |
| `pptx-save.spec.ts`        | saving while slide text is being typed or committed: nothing pending is left out                                                         |
| `pptx-qa2.spec.ts`         | presentation regressions (QA 2): Tab levels, undo of slide list edits, table cell text, notes export                                     |
| `pptx-qa3.spec.ts`         | presentation regressions (QA 3): undo / redo of text typed in a shape, the state of the buttons, typing and the slide list               |
| `pptx-columns.spec.ts`     | a text box with columns keeps its vertical anchor (top, middle, bottom); typing into it                                                  |
| `pptx-shadow.spec.ts`      | shape shadows: a plain opaque box casts a box-shadow, any other shape a drop-shadow filter                                               |
| `focus-qa3.spec.ts`        | the keyboard after a dialog, a thumbnail or a sheet tab: focus trap, focus return, Ctrl+S                                                |
| `file-menu.spec.ts`        | every File entry: New, Open (conversions), Import, Save, Rename, Download as, Details, Print, About                                      |
| `pdf.spec.ts`              | PDF files with pdf.js: text selected with the mouse and copied, links, bookmarks, zoom, long files, File menu, no pdf.js                 |
| `password.spec.ts`         | protected files: the password dialog (wrong, right, cancelled), saved without one, File → Open with unsaved changes, headless            |
| `permissions.spec.ts`      | `allowSave` / `allowDownload` combinations, image download, Ctrl+S / Ctrl+P                                                              |
| `color.spec.ts`            | custom colors (system picker, recent list, persistence) in the 3 formats                                                                 |
| `code.spec.ts`             | code blocks in Markdown and source files: syntax colors, editing, bytes and line breaks kept                                             |
| `markdown-math.spec.ts`    | TeX math in Markdown: drawn as MathML, edited around, saved as written, printed and exported                                             |
| `markdown-footnotes.spec.ts` | footnotes of a Markdown file: on their pages, from mark to note and back, Find, copy, delete, cut and paste, print, downloads          |
| `comments.spec.ts`         | comments in the 3 formats: on a selection / cell / slide, replies, mentions, resolve, undo, saved                                        |
| `comments-collab.spec.ts`  | comments in a shared room                                                                                                                |
| `collab.spec.ts`           | two editors on `scripts/collab-server.ts`: live edits, presence, File menu in a room                                                     |
| `collab-qa3.spec.ts`       | two editors in a room: a slide added by one does not end the text the other types; rows inserted by one move the cell the other types in |
| `security.spec.ts`         | crafted files: nothing is requested from another host, no script runs, SVG is not a same-origin document                                 |
| `embed.spec.ts`            | `<office-viewer>` (shadow DOM, attributes, `file`, `fonts`) and `mount()`                                                                |
| `sdk.spec.ts`              | the standalone packages (diagram, mermaid, plantuml, graphviz, markdown) in a page                                                       |
| `fonts.spec.ts`            | host fonts (a generated test font): loaded before measuring, timeout, failure, late web fonts                                            |
| `font-read.spec.ts`        | fonts read from their files: widths against the browser's layout, subsets and unpacked WOFF2 as fonts a browser takes                    |
| `icons.spec.ts`            | host icons in the 3 formats; the built-in ones without `icons`                                                                           |
| `components.spec.ts`       | host UI components: Button, More, Dialog (prompts) in place of the engine's                                                              |
| `ui-layout.spec.ts`        | toolbar overflow (More), host dialogs: focus, submit once                                                                                |
| `controller.spec.ts`       | the controller and headless mode: state, commands, file actions, replaced documents                                                      |
| `chrome.spec.ts`           | host-placed controls (`ZoomBar`, `FormatBar`, `OutlineList`, `SheetTabs`…) around a headless viewer                                      |
| `format-controls.spec.ts`  | host formatting controls: focus kept while typing a size, the logical target of commands                                                 |
| `locale.spec.ts`           | UI texts: German, partial overrides, switching, unknown locales                                                                          |
| `locale-docx.spec.ts`      | documents in German: status, toolbar, page setup                                                                                         |
| `locale-xlsx.spec.ts`      | spreadsheets in a locale: sheet menu texts, numbers typed with a decimal comma, the size box                                             |
| `controller-built.spec.ts` | the built package: the controller across locale / UI updates, a replaced document, save                                                  |
| `format-built.spec.ts`     | the built package: host formatting through the real worker, saved and reopened                                                           |
| `locale-built.spec.ts`     | the built package: browser default formatting, opt-in German, plural forms, clipboard and Visio texts                                    |
| `ui-built.spec.ts`         | the built package: nested providers; every entry imported without a DOM                                                                  |

The `*-built.spec.ts` files run against `dist/`: `bun run build` first (they refuse a stale build).

`E2E_BROWSER=firefox bun run test:e2e` (or `webkit`) runs the suite in Playwright's Firefox / WebKit (`bunx playwright install firefox`): a look at another engine. The suite is kept green in Chromium; what differs elsewhere is listed in [Features](features.md#browsers).

`E2E_CPU=4 bun run test:e2e` has Chromium run the page four times slower (CPU throttling), as a busy CI runner may, and gives each test four times as long: a look for tests that read the page after a fixed wait or too short a one, and for what a slow machine does differently (a click before the layout has reached its target, keys typed before the worker has answered). The whole suite takes about 2.5 times as long.

Docker containers started or stopped while the suite runs make Chromium drop the requests in flight (`net::ERR_NETWORK_CHANGED`): documents then fail to load after 30 s, many tests in a row. On Linux, run the suite in a network namespace of its own (`sudo unshare -n`, then `ip link set lo up` and the suite as your user).

CI runs a test that fails once more (`--retry=1`, unit and browser tests). One that passes then is listed in the run's summary and as a warning (`scripts/retried.sh`): a flaky test, to fix.

`test/collab-fuzz-docx.test.ts` is the seeded DOCX fuzzer on the harness XLSX and PPTX use (`test/collab-fuzz-lib.ts`, driver `test/collab-fuzz-docx.ts`): two or three replicas, connection drops and reconnects, log replay and `compact`, sentinels, and a failing seed replays bit for bit and shrinks to a few events. Its actions: typing, deleting, Enter, joins, formats, links, tables (cells, rows, columns), undo, redo, comments (replies, resolved, deleted), tracked changes (accepted, rejected), lists, styles, page, headers and footers, pastes, pictures. Beside the files it checks each replica's worker against its model, how the replicas show the document, and their fingerprints. `FUZZ_SEEDS=1000 FUZZ_FROM=1 bun test test/collab-fuzz-docx.test.ts` runs more seeds; `FUZZ_SEED=17` one, with every event logged. Seeds that once failed run every time (`REGRESSIONS`). Each run also takes the room's snapshots as a server does (one halfway through the log, the next from it) and joins a copy of the upload from the last: it must be the replicas' document.

With server snapshots (`runSeed(…, { snapshots: true })`), the server takes snapshots as the run goes on, and a new replica joins from each, two at most, while the others edit, drop and reconnect. The newcomer opens the file a snapshot is joined from (a DOCX room's upload). The DOCX fuzzer runs 20 such seeds by default. `FUZZ_SNAPS=1` runs only those, as many as `FUZZ_SEEDS`, in both fuzzers (`test/collab-fuzz-xlsx-pptx.test.ts` too). The snapshot draws come from a stream of their own, so a seed without them is the run it was before. A divergence report says whether the replicas' fingerprints differ too, in which case the hub would stop one of them.

Raise `OPS_REV` (`src/collab/protocol.ts`) with any change after which a client from before could not apply an operation, or would hold another document after it (another fingerprint): the hub then keeps the two apart. A newer client must still apply what an older one made, since a room's log and snapshots hold it. Where it cannot (revision 10 reads a Markdown file as another document; 77 draws diagrams otherwise, in Markdown, HTML and diagram files; 107 splits some CSV files otherwise), the client says what it needs (`hello.needs`, `MARKDOWN_REV`, `HTML_REV`, `DIAGRAM_REV`, `CSV_REV`, `MARKDOWN_HTML_REV`, `MARKDOWN_ITEM_REV`, `MARKDOWN_RULE_REV`, `MARKDOWN_CELLS_REV`, `DRAWN_REV`: the last six only for a file that does read otherwise, `info.readAnew`, `info.readHtml`, `info.itemHeads`, `info.firstRule`, `info.readCells` and `info.umlBlocks`; 138 reads the HTML of a Markdown file; 162 reads a heading that is a list item as one paragraph, and draws some Mermaid and PlantUML texts that were not drawn before, and a text not drawn has other paragraphs than a picture; 164 shows the text between two rules at the start of a Markdown file; 165 reads more forms of a date in Gantt charts, one of which may then be too large to draw: raise `DRAWN_REV` with every change to which texts are drawn; 166 reads the tables of HTML of a Markdown file with Markdown in their cells) and the hub refuses it such a room.

An upgrade does not rest on that replay being faithful: rooms are snapshotted by the build that made their batches ("Upgrading" in docs/collaboration.md). To see what an operation you change does to a log made before, `test/collab-old-logs.test.ts` replays logs recorded with a released build (`test/fixtures/rooms`, synthetic documents). `CHANGED` there names the cases this build shows otherwise than the release did; each case with `old` also joins from the release's own snapshot of the whole log, which must show exactly what the release did. When your change moves a case into or out of `CHANGED`, say in the list why. To add a case, say what is done and what takes it back in `scripts/room-log.ts`, and record the fixtures again with a checkout of the release:

```sh
git worktree add /tmp/release v0.23.1 && ln -s "$PWD/node_modules" /tmp/release/node_modules
bun scripts/room-log.ts /tmp/release test/fixtures/rooms
```

Replicas can also save along the way (`{ saves: true }`, `FUZZ_SAVES=1`): nothing is done with the file, and what a replica saves later, and the fingerprint it reports, must be those of one that never saved. Every run compares the replicas' fingerprints before it saves any of them, as the hub does while they work. The XLSX and PPTX fuzzer runs seeds with snapshots and saves by default (its second test per format: `FUZZ_JOINED` seeds, 40, after the ones that once failed, `JOINED`). Its PPTX text edits are made as a view makes them: from the model of the text, by reference to its paragraphs and runs, with formats, splits and line breaks, some of them from a model taken before others changed the text.

The wider families (`{ wide: true }`, `FUZZ_WIDE=1`) add what the usual runs leave alone: in a workbook, sheets added, copied, moved, hidden and deleted, replies to comments (to a thread that is not there yet, too), fills, cleared cells, replaced and pasted text, grid lines, borders and protection, formats of whole rows and columns, rows fitted to their cells; in a presentation, pictures, slides copied and hidden, the text of table cells, shapes reordered, grouped, formatted and pasted, backgrounds, layouts, replies. They are drawn from a stream of their own, so a seed without them is the run it was. The XLSX and PPTX fuzzer's fifth test per format runs them with snapshots and saves (the seeds that once failed, `WIDE`, then 10 more), and its sixth the seeds that failed with settings of their own (`OWN`: more actions, another base).

The XLSX runs start from a workbook written by this engine's own rules, where a cell one replica writes again and another leaves as the file has it is the same bytes either way. The third XLSX test (`{ base: 'excel' }`, `FUZZ_BASE=excel`) starts from the workbook as Excel saves it: numbers with 17 digits (`1.1000000000000001`), and formulas whose value one cell can hide from another (`MIN`, `IF(OR(…))`, `IF(COUNT(…)>=8,…)`), so that two edits made at once change a value and change it back in one replica only. The DOCX fuzzer's runs with snapshots save along the way too.

`test/docx-block-order.test.ts` has a small random search of its own: tables deleted, text deleted across their places, paragraphs split, tables pasted, undo and redo, by one editor and by two at once. The saved file, opened again, must have the editor's order, and (one editor) the bookmarks, sections and content controls, which the editor does not show, must be around the same blocks of the file as before. No name in it may have a prefix that is not declared there: some of the content controls declare one of their own. `ORDER_SEEDS=3000 bun test test/docx-block-order.test.ts -t random` tries more seeds.

The collaboration fuzz test for DOCX (`test/collab-docx.test.ts`, "concurrent typing … converge") lets two editors edit the same paragraphs with random delays, then compares them, their saved files byte for byte, and their fingerprints (`collab.digest`). A seed says what is tried, not how the timers interleave it, so the same seed does not fail twice in the same way: a rare difference is found by running thousands.

- `FUZZ_SEEDS=3000 bun test test/collab-docx.test.ts -t converge` runs seeds 1 to 3000 instead of the few the suite has: about a third of a second each on a quiet machine. `FUZZ_FROM=5000` starts elsewhere.
- `FUZZ_MIX` picks what the steps do: `plain` (the usual mix), `tables` (half the steps insert a table, type in a cell, undo or redo), `cells` (typing in cells, undo and redo) `rich` (a third of the steps put a comment on text, a picture in, make a list, or start / stop tracking changes: what a save numbers) or `doc` (a third of the steps change the page's margins, a header or footer, a paragraph's style or a style from a paragraph, or paste paragraphs and tables). The usual mix hardly ever puts those together: it passed 2000 of 2000 seeds on a tree where `tables` failed 49 of 1000. Given without `FUZZ_SEEDS`, it runs the suite's seeds of that mix only.
- When the copies differ, the test prints the last steps and the room's last batches; when their saved files differ, where they differ first and the paragraphs whose runs differ. Read which operations the difference involves, then run a mix weighted to those.
- Each copy's worker must hold what its editor's model writes, paragraph by paragraph: one that does not names the paragraphs (a write lost, or a model changed by an answer to something it did not write).
- The two copies must show the document the same: each paragraph's look, style, list marker, and the look of each character. These are worked out, not written: each copy converts what it receives, and what is new where it is made (a split, a join, a table's cells, the first text of an empty paragraph).
- The room's history applied to the uploaded file by `compact` (with an editor that has no view, as a server does) must have the copies' fingerprint.
- `DEBUG_COLLAB=1` also replays the room's log in a third editor when the files differ, and says which copy the replay agrees with, paragraph by paragraph: the other one went wrong (its rebase, or an op that did not say all it did). The room's log follows, one line per op (`DEBUG_FROM_SEQ=40` starts it at batch 40).

`bun test` only runs `test/` (`bunfig.toml`); `bun run test:e2e` runs `e2e/`.

## Site (GitHub Pages)

`.github/workflows/pages.yml` deploys on every push to `main`:

- [p10node.github.io/office-engine](https://p10node.github.io/office-engine/): docs rendered from `README.md` + `docs/*.md`
- [p10node.github.io/office-engine/demo/](https://p10node.github.io/office-engine/demo/): the playground (heavy samples generated in CI)

One-time setup: **Settings → Pages → Source: GitHub Actions**. Build locally: `bun run build:playground && bun run build:site` → `dist-site/`.

"Share live" needs a collaboration hub; the static demo has none, so pass one: `?collab=https://your-hub.example`.

## Release

### Release process

CI (`.github/workflows/ci.yml`) runs typecheck, tests, the library and SDK package builds and `npm pack --dry-run` of each package, and the browser tests, on every push to `main` and every PR.

To release, push a branch named after the version:

```sh
git switch -c v0.2.0 main
git push -u origin v0.2.0
```

`.github/workflows/release.yml` then runs CI, sets `version` in `package.json` and every `packages/*/package.json` to match the branch (committing `chore(release): v0.2.0` onto the branch if any differs), pushes the `v0.2.0` tag, creates the GitHub release with the npm tarballs attached, and publishes to npm with provenance.

Released together, at one version (the SDK packages compile in the engine's code):

| Package                  | From                |
|--------------------------|---------------------|
| `@p10node/office-engine` | repository root     |
| `@p10node/diagram`       | `packages/diagram`  |
| `@p10node/mermaid`       | `packages/mermaid`  |
| `@p10node/plantuml`      | `packages/plantuml` |
| `@p10node/graphviz`      | `packages/graphviz` |
| `@p10node/markdown`      | `packages/markdown` |
| `@p10node/convert`       | `packages/convert`  |

A package whose version is already on npm is skipped; one that fails to publish does not stop the others (the job fails at the end). Re-running the failed job publishes what is missing; so does publishing the tag again by hand once its branch is gone or its run is old: **Actions → Release → Run workflow**, with the tag (`gh workflow run release.yml -f tag=v0.2.0`). Typical case: a package's trusted publisher was fixed after the release ran.

- Release notes: optional `docs/releases/<tag>.md`, placed above GitHub's generated commit list.
- The version a build names (File → About, the export `VERSION`): `main` keeps the `version` it started with in `package.json`, so a build takes that number only at the commit tagged `v<version>`, which is what the workflow builds; any other build is `0.0.0-dev+<commit>` (`scripts/build-info.ts`, the `define` of the Vite configs). The workflow fails if the build it is about to publish names another version than the branch. A tag published again by hand that was released before builds named their version (v0.24.0 and older lines) has none, and is not checked.
- Prereleases (`v0.2.0-rc.1`) are marked prerelease on GitHub and go to the `next` dist-tag; others go to `latest`.
- Re-running the workflow is safe: an existing tag, release or npm version is reused.
- Versions are immutable: pushing new commits to a branch whose tag already exists fails. Cut a new version branch.

npm auth is [Trusted Publishing](https://docs.npmjs.com/trusted-publishers) (OIDC): the workflow uses no token secret. Each package trusts this repo and workflow, set up once with 2FA:

```sh
for p in office-engine diagram mermaid plantuml graphviz markdown convert; do
  npm trust github "@p10node/$p" --repo p10node/office-engine --file release.yml --allow-publish
done
```

`npm trust` needs npm >= 11.15.0 and only works on a package that already exists on npm, so a **new package** is bootstrapped once, either way:

- **Placeholder** (as `@p10node/office-engine` was): publish a `0.0.0` by hand with 2FA, run `npm trust` for it, then release as usual

  ```sh
  bun run build:packages
  cd packages/mermaid && npm version 0.0.0 --no-git-tag-version && npm publish --access public && git checkout package.json
  ```

- **Token for one release**: add a granular npm token (read and write on `@p10node`, *Bypass 2FA*) as the repository secret `NPM_TOKEN`, release (packages not on npm yet are published with it, the others through trusted publishing), run `npm trust` for the new packages, then delete the secret and the token
