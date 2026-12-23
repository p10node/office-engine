# Real-time collaboration

Everyone who opens the same base file in the same room edits it together, like Google Docs: changes appear live, collaborators show up as avatars and their position is drawn in their color (DOCX caret and selection, XLSX selected range, PPTX selected shape). Edits made while offline sync on reconnect.

```bash
bun run collab   # reference hub on :8787 (DATA=./collab-data or S3_BUCKET=… persists rooms)
bun run dev      # playground: open a file → "Share live" → send the link
```

```tsx
// open the room's latest snapshot and join from it: only later edits are replayed
const { snapshot } = await (await fetch(`https://hub.example.com/rooms/${id}`)).json()

<DocViewer
  src={`https://hub.example.com/rooms/${id}/file?base=${snapshot}`}
  editable
  collab={{ transport: 'wss://hub.example.com/collab', room: id, base: snapshot, user: { name: 'Ann' } }}
/>
```

`base` is the snapshot the client joins from, and `src` must be the file to open for it: `file?base=N` serves that file. For an XLSX or PPTX room it is the document at `N`. For a DOCX room it is the upload: the hub's welcome brings it to `N` (see [DOCX snapshots](#docx-snapshots)). Without `base` the client assumes the original upload (`/rooms/:room/file` without `seq` or `base`) and replays the whole history.

Without React: `mount(el, { src, collab })`, `<office-viewer src="…" collab="wss://…/collab" room="doc-42" user="Ann" base="42">`, or `startCollab(client, options)` on a `DocumentClient` (`@p10node/office-engine/collab`, no React).

## How it works

- The hub (`CollabHub`, runtime-agnostic) only orders batches of operations, keeps the log and relays presence. Plug it into any WebSocket server (`scripts/collab-server.ts` does it for Bun) or implement `Transport` for your own backend.
- Clients apply their edits immediately. When a collaborator's batch was ordered first, a client rolls its pending edits back, applies that batch, then replays its own (transformed) — so every client ends up with the same document. Newcomers join from the latest snapshot and replay the batches after it.
- Structural changes (inserting / deleting rows or columns, the sheet list, the slide list) wait for the hub's order (one round trip).
- Every copy saves the same bytes, not only the same content. An edit carries what it resolved where it was made (a sort its order, a filter its range, a format its style as content), so each copy applies the same thing. An edit rolled back leaves no trace in what is saved: the marks that tell the XLSX writer which rows and sections to write again go with it. Marks that a collaborator's edit set meanwhile stay. Edits whose outcome depends on their order (two changes of one sheet's validation lists, two that add styles) are applied in the hub's order everywhere. A formula's value is written again once the formula was computed again, whether or not the value is another: which formulas an edit computes is the same in every copy, which of them changed depends on what a copy applied before (so a workbook saved after an edit spells the values of the formulas that read the edited cells as this engine does, where the file had Excel's 17 digits). Where a file lists things the document holds as a set, the writer lists them in an order of their own, not in the order they were made: comments (as read, then by time), merged cells. What a writer must name and the document does not (a new comment author, a mention, a note's box) gets a name made from what it names, never a random one; the drawing of a sheet's notes is made at each save from the one the file had, not from the last save's. So two copies with different histories save the same file, and one copy saved twice writes it again as it was.
- A batch reaches the other clients, and is acknowledged to its author, only once it is stored (when `onBatch` returns a promise, as `RoomStore.append` does): what any client holds as the room's history is on disk. A hub that crashes or restarts loses nothing a client has, since the author of a batch not yet stored still holds it and sends it again. A client that reconnects says which batch its state ends with; if the room's history no longer has that batch there (a restored backup, a log cut), it is told to reopen instead of carrying on with a history the room no longer has.
- Every client reports a fingerprint of its document (`collab.digest`: 16 hex digits over content, not bytes) when it is quiet, and the hub compares the fingerprints of the same `seq`. If a copy differs from what a strict majority of the connected copies reported, it is told it went out of step (`diverged`) and stops, before what it saves or sends spreads the difference. When there is no majority (two copies, one each), the hub's `arbiter` decides by rebuilding the room from its log (the reference server does this). Without an arbiter, every copy in the split is told. XLSX and PPTX fingerprint their content; DOCX the file a save would write (`docxDigest`: two copies that hold the same document save the same bytes). The reference server's arbiter rebuilds a room from the nearest snapshot and the batches after it (a DOCX room with an editor that has no view). A client reports its fingerprint only to a hub whose `welcome` says it compares them, so a newer client still works with an older hub, without the check.
- A room's copies all run one revision of the operations (`OPS_REV`, said in `hello.rev`): the highest that joined. When a newer editor joins, the copies of an older one are told to load the page again (`This shared document is now edited with a newer version of the editor…`), before an operation they could not apply reaches them. A client of a revision below the room's is refused (`This shared document needs a newer version of the editor`). The revision of what a room holds is kept with its batches and snapshots (`Batch.rev`, `Snapshot.rev`), so the rule holds after a restart. A client from before revisions says none and is of revision 0. A hub does not let a room move past the revision its own build knows (`maxRev`): update the server before the clients (`compact` refuses a history made by a newer editor than the server's)

| Format | Shared as                                                         | Same thing edited at once                                                                             |
| ------ | ----------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------- |
| DOCX   | text splices per paragraph, paragraph and table states            | characters merge inside a paragraph; split / join / paragraph format: last writer wins                |
| XLSX   | cell values, formats, layout, fill / sort, row & column structure | last writer wins per cell and property; inserted / deleted rows and columns shift the other edits     |
| PPTX   | shape text, shape edits, slide list                               | last writer wins per shape                                                                            |
| all    | comments (one op per comment set / deleted)                       | last writer wins per comment; DOCX ranges travel with the text, XLSX threads move with rows / columns; in a workbook or a presentation a thread goes with its replies |

## Storage, snapshots and version history

Saving an edit never rewrites the document:

- Every batch the hub orders is appended to the room's op log. `RoomStore` buffers batches and writes them as one small segment per flush (every 250 ms on S3).
- Every `SNAPSHOT_EVERY` batches, and when the last editor leaves, the server replays the new batches onto the latest snapshot (`compact`, on a worker thread) and stores the result as the next snapshot. That is the only time the document file is written again. A DOCX snapshot also stores its `init` (see [DOCX snapshots](#docx-snapshots)).
- Snapshots and the op log together are the version history: the document at any `seq` is the nearest older snapshot plus the batches up to `seq`. Each batch records its `time` and `user`.
- Downloading needs no server work: the browser exports the document it already holds.

`RoomStore` works on any key → bytes store (`BlobStore`: `get` / `put` / `list` / `delete`):

| Key                                       | Content                                                     |
| ----------------------------------------- | ----------------------------------------------------------- |
| `{room}/head.json`                        | latest snapshot: `{ epoch, seq, size, name, type, time }`   |
| `{room}/{epoch}/snap/{seq}.bin`           | the document at `seq` (`0`: the uploaded file)              |
| `{room}/{epoch}/snap/{seq}.json` / `.ctx` | snapshot metadata / merge context                           |
| `{room}/{epoch}/snap/{seq}.init`          | DOCX: the operations that bring the upload to `seq`         |
| `{room}/{epoch}/ops/{first}-{last}.jsonl` | ordered batches, one segment per flush                      |

Uploading a new file starts a new epoch and deletes the previous one. The upload (`0.bin`) is kept, whatever `KEEP` says, while a kept snapshot is joined by opening it.

### Reference server

| Variable         | Default | Meaning                                                                                                              |
| ---------------- | ------- | -------------------------------------------------------------------------------------------------------------------- |
| `PORT`           | `8787`  | HTTP + WebSocket port                                                                                                |
| `DATA`           | –       | store rooms in this directory                                                                                        |
| `S3_BUCKET`      | –       | store rooms in S3; credentials from `S3_REGION`, `S3_ENDPOINT`, `S3_ACCESS_KEY_ID`… (or `AWS_*`), see `Bun.S3Client` |
| `PREFIX`         | –       | key prefix in the store                                                                                              |
| `SNAPSHOT_EVERY` | `500`   | batches between snapshots (`0`: only when a room goes idle)                                                          |
| `KEEP`           | `0`     | snapshots kept per room; `0` keeps all (full history), otherwise older snapshots and their batches are deleted       |

| Request                                | Result                                                                                                      |
| -------------------------------------- | ----------------------------------------------------------------------------------------------------------- |
| `PUT /rooms/:room/file`                | sets the room's document (body = file, header `X-File-Name`) and starts a new history                       |
| `GET /rooms/:room`                     | `{ name, size, seq, snapshot, peers }`                                                                      |
| `GET /rooms/:room/file?base=S`         | the file to open to join from snapshot `S` (header `X-Collab-Base`): the document at `S`, a DOCX room's upload |
| `GET /rooms/:room/file?seq=N`          | the document at `N` (Range support, header `X-Collab-Seq`); between snapshots it is built on demand         |
| `GET /rooms/:room/file`                | the uploaded file (`seq` 0)                                                                                 |
| `GET /rooms/:room/history?after=N`     | `{ seq, snapshots: [{ seq, size, time }], edits: [{ seq, time, user }] }`                                   |
| `ws://…/collab`                        | hub protocol (`src/collab/protocol.ts`)                                                                     |

### Your own backend

```ts
import { CollabHub, RoomStore, compact, type BlobStore } from '@p10node/office-engine/collab'
import { DocumentClient } from '@p10node/office-engine/core'

const store = new RoomStore(myBlobStore)              // e.g. S3: get / put / list / delete
const hub = new CollabHub({
  onBatch: (room, b) => store.append(room, b),         // a promise: sent to the clients once stored
  loadLog: (room) => store.load(room),                 // may return a promise
  onIdle: (room) => void takeSnapshot(room),
  arbiter: (room, seq) => digestAt(room, seq),         // optional: settles copies that disagree with no majority
})

/** the fingerprint of the room's document at `seq`, rebuilt from the stored log (as `takeSnapshot`, then `collab.digest`) */
async function digestAt(room: string, seq: number) {
  const head = await store.head(room)
  if (!head || head.seq > seq) return undefined          // (the nearest older snapshot works too: see scripts/collab-server.ts)
  // the file a snapshot is replayed onto: its own, or the upload for a DOCX one (`store.opens`)
  const client = await DocumentClient.open(new Blob([(await store.file(room, (await store.opens(room, head.seq))!))!]), { worker: false })
  try {
    await compact(client, { from: (await store.snapshot(room, head.seq))!, batches: await store.batches(room, head.seq, seq) })
    return (await client.direct('collab.digest')) ?? undefined
  } finally {
    client.destroy()
  }
}

async function takeSnapshot(room: string) {
  const r = hub.rooms.get(room)
  const head = await store.head(room)
  if (!r || !head || r.seq <= head.seq) return
  const base = new Blob([(await store.file(room, (await store.opens(room, head.seq))!))!])
  const open = () => DocumentClient.open(base, { worker: false })
  const client = await open()
  // `fresh`: a DOCX snapshot's `init` is checked on another copy of the upload (it throws rather than give a wrong one)
  const snap = await compact(client, { from: (await store.snapshot(room, head.seq))!, batches: r.log.filter((b) => b.seq > head.seq), fresh: open })
  const file = new Uint8Array(await (await client.call('save')).arrayBuffer())
  client.destroy()
  if (await store.save(room, head, { ...snap, sites: r.nextSite }, file)) hub.snapshot(room, snap)
}
```

- A snapshot carries a merge context (`ctx`, the last `window` = 1000 batches as applied), so batches still based on an older state (an editor coming back online) merge correctly for clients that joined from it.
- `hub.snapshot()` keeps `retain` (1000) batches below the latest snapshot in memory for clients reconnecting from older states; older ones must reopen the document.
- A batch based further back than `maxBehind` (4000) batches, or below what the room still has, is refused: the sender is told to reopen the document. Sequenced, it would stop every client that receives it, and every one that replays the log later.
- Who may edit is the server's to say: `hub.connect(send, { readOnly: true })` relays presence and refuses ops (a viewer that cannot edit is otherwise only kept from editing by its own page).
- `compact` works headless, DOCX included (with an editor that has no view). Run it on a worker (`DocumentClient.open(file, { worker: () => new Worker(…) })`) so large sheets don't block the server.

### DOCX snapshots

DOCX operations name paragraphs and runs as the uploaded file has them: paragraph ids are given in reading order, and runs point to the runs of the source. A file saved from a snapshot would number them otherwise, and the history after it would land elsewhere. So a DOCX room keeps its upload as the file every copy opens. A snapshot adds the operations that bring the upload there (`Snapshot.init`, worked out by `compact`):

- what the history did to the document as a whole (styles, page, headers and footers), its pictures, links and comments, in the log's order;
- the top-level blocks that are not as the upload has them, region by region, each replaced by what the document holds there.

A client that joins from such a snapshot opens the upload (`file?base=S`). The hub's `welcome` sends it `init`, which it applies before the batches after `S`. Every copy then has the same paragraph ids, whether it joined before the snapshot or after it. `origin`, the fingerprint of the upload as a copy holds it once opened, guards the join. A host that opened another file (the document at `S`, `file?seq=S`) would have the history applied a second time. Its session stops instead, with a message that names the base file. A client from before this version does not say that it can apply `init`. The hub refuses it such a snapshot (`This shared document needs a newer version of the editor`); it can still join from the upload while the room's log goes back to it.

The snapshot's own file, `{seq}.bin`, is the document at `seq`: it is what `file?seq=S` serves (version history, downloads).

Given `fresh` (a function that opens another copy of the upload), `compact` applies the `init` it worked out to that copy, as a joining client would. The fingerprint must be the one of the document the history built, or `compact` throws and there is no snapshot. The room then goes on as before: newcomers open the upload and replay the history. The reference server passes it for every snapshot.

### XLSX and PPTX snapshots

An XLSX or PPTX snapshot is the document saved at `seq`, and a client joins from it by opening that file (`file?base=S`). The copy it then holds is the copy of a client that was there from the upload: the same fingerprint, and the same bytes when it saves. Three things make that so.

**An operation says what it does.** Nothing a copy would have to hold from before the snapshot goes into applying one:

| operation | carries | instead of |
| --- | --- | --- |
| a text edit in a slide (`text`) | the paragraphs it writes, as XML (`xml`; none: the edit did nothing where it was made, its shape being gone) | references to the runs of the text as the file first had it (`paras`), which a file saved since no longer has |
| undo / redo (`revert`) | what the operation taken back had changed (`rec`): cells with their formats as content, layout, rules; shapes before and after. `null`: the copy that takes it back holds no record of it, and nothing is taken back anywhere | the name of that operation, for each copy to look up its own record of it |
| a picture inserted in a slide | the part that holds its image (`media`) | the key it was sent under |

The copy that makes the edit works the content out (the first time it applies the operation) and shares the operation with it. Every other copy, a rebase and `compact` apply what it says. The references a slide's text model gives (`k`, `src`) are a copy's own: they name the text as it is now, so a word made bold stays bold when the text is typed in again, and a reference taken from an older model keeps its meaning. An operation from before this (a text edit with `paras` only, a `revert` with no `rec`) is still applied, by the copies that hold what it names.

**The store keeps a comment as the file gives it back.** `comments.set` makes it so before it stores it: the time to the second; in a workbook the id as a GUID (made from the id given when that is none: the comment still answers to the id it was given), the author without initials, one thread per cell (a thread set on a cell that has one answers it, and the hub's order says which of two set at once is the thread); in a presentation the place on the grid the file counts in (EMU), inside the slide. A thread anchored to a shape stays where the document has it when the shape moves: it is then written anchored to its slide. Text is kept without the characters XML has no place for. The people a presentation's comment mentions are kept as reading the file finds them (in its text, a name and an id, the longest name first): the file has no mention of its own, so a copy that read them and one that was given them may hold two people of one name in another order, and the fingerprint leaves the mentions out. It also leaves out the place in its file of a filter criterion kept as read.

**A workbook and a presentation keep their threads whole.** The store holds what a file holds, no more: a thread on a cell of a sheet, or on a slide, that the document has, and replies with their thread. A thread that is deleted takes its replies with it. A reply to a thread that is not there, and a thread on a sheet or a slide that is not there, are not kept: `comments.set` changes nothing. Kept and hidden, as they were, such comments stayed with the copies that had been there and showed on those only, the day their thread was set again or a new sheet took the part name of the one deleted. The operation that deletes a thread is taken back with the replies it took, and comments set by two people at once are applied in the hub's order: a thread deleted here and answered there is deleted with its answer, or deleted before an answer that is then not kept. A file that has a reply to no thread is read without it. A document keeps its comments as they are set: every copy of a DOCX room opens the same file and applies the same operations.

**A save is the document.** A save writes into a copy of the package and keeps nothing: the workbook or the presentation goes on as if it had not been saved, and what it saves later is what a copy that never saved does. What a save writes does not depend on the file that was opened either:

- the persons / authors list is the people the comments name, in the order of their ids, and goes with the last comment;
- a comment part made for a sheet is numbered as the sheet's part is; the shapes of a sheet's notes are numbered by their cells; a note that moved says its id (`guid`), and is read again under it;
- what is added to a package's lists stands where the list as it is says (the content types before the first greater name; the relationships made here after the file's own, by id), and a list left empty is no part;
- a row that holds nothing, an empty cell with no format, sheet views that say nothing and the name of a filter that is gone are not written;
- the names a workbook keeps for the filters of its sheets stand in the order of their sheets, after the sheets changed places too; a sheet's view says `showGridLines` first, and closes itself when it holds nothing; the drawing of a sheet's notes is numbered by the sheet's part, not by its place in the list;
- a workbook asks to be calculated when opened (`fullCalcOnLoad`) once a sheet was written again, and goes on asking after that sheet is deleted, as the file saved in between does;
- a value computed again is written into the cell that holds the formula (or that an array formula fills) now: a cell whose formula was typed here and taken back, to put a collaborator's edit before it, keeps the bytes of the file;
- a picture is one part however many times it is added, also in a copy whose file had it already; a copy of a slide points at the pictures it shows, not at one whose bytes arrived before its shape.

What formulas on a circular reference show does not depend on the order they were typed in, which a copy that read them from a file does not share: every formula on a circle of two or more shows `#REF!`. A formula that reads only itself is computed as before.

DOCX keeps its own rule (the upload is the file every copy opens), and its saved bytes are unchanged.

## Limitations

- Undo / redo only touches your own changes: a cell someone else typed over since is left as they left it. In a document, undo of typing in a paragraph someone else typed in since takes back your characters only; where the two changes are of the same characters, or yours was a change of formatting or of several paragraphs, that step is left out
- A slide someone else adds, moves or deletes does not end the text you are typing in another slide: it goes on in its slide (the editing ends when that slide itself is deleted)
- A formula typed while someone else inserts / deletes rows or columns, or renames a sheet, is rewritten with that operation (it reads the cells meant)
- A cell edit carries the `locale` its numbers were typed in ([API](api.md#numbers-typed-in-a-locale)): every participant and `compact` read `1,5` typed with `de-DE` as 1.5, whatever their own `locale`. Each replica takes the locale's separators from its own `Intl` data; spaces and apostrophes are read in all their forms, so the usual differences between browser and server versions do not change a value. A participant running an older version reads such an edit with a decimal point
- A DOCX snapshot's `init` grows with how much of the document changed since the upload, not with the length of the history. Every picture inserted in the room travels in it, even one that was deleted since: a shared undo may bring it back
- An undo of a large change carries that change (every cell of a paste, with its formats): the operation is about as large as the one it takes back
- An undo says the value, the formula and the format of a cell, the layout and the rules. What the uploaded file held of a cell beyond that (the fonts inside a rich text, a picture in a cell, a what-if table) comes back only in a copy whose file still has it: one that joined from a snapshot taken after the cell was typed over saves the cell's plain value. A filter criterion of a kind kept as read (custom, top 10, date, colour) stays through an undo while the filter has it; an undo that puts back a filter that was taken off puts it back without that criterion, for everyone
- A thread that a sort moved stays where it is when the sort is undone and another thread was set meanwhile on the cell it came from (a cell holds one thread)
- A workbook comment is kept under a GUID: one set with another id is listed under the GUID made from it
- In a document, what two people do to one paragraph at the same moment is both kept: text typed inside a range someone else makes bold, deletes or types over; text typed in a paragraph someone else splits (Enter), joins to the one before it, or gives a style or a list (it goes to the half of the split it was typed in). Two changes of whole paragraphs at once (two pastes over the same lines, a paste and a split) are not merged: the one sequenced last is what stays
- In a spreadsheet, a sort moves the rows as it found them, for everyone: a cell typed at the same moment goes with its row, wherever the sort put it, and a formula typed reads the cells of its row there (the rows are not sorted again by the new value). A sort of more than 20,000 rows is sorted again by each participant instead, from the cells as the room has them when the sort is sequenced (the same rows for all), and a cell typed in it at that moment stays at its place
- A filter hides the rows as it found them, for everyone: a cell typed at the same moment does not show or hide its row. A filter that hides more than 20,000 separate runs of rows is worked out again by each participant instead, from the cells as the room has them when the filter is sequenced (the same rows for all)
- The cell you are typing in and your selection follow their rows and columns when someone else inserts, deletes or sorts them; when the row or column of the cell you type in is deleted, the typing is given up, with a message
- Deleting rows / columns can't be undone while collaborating
- Undoing your own row or column insert follows what happened since: rows that others inserted among yours, or that were deleted, are left as they are
- Shared undo in a spreadsheet or a presentation puts back only what that change changed, and only where nobody changed it since. A column width, a merge, a row height, a shape or a slide background that someone else changed afterwards stays as they left it. A data validation change is not undone if someone changed the rules in its range since
- Importing a delimited file (`xlsx.import`) is refused in a shared session: add a sheet and set its cells instead
- In a spreadsheet, a comment follows its row through a sort. In a sort of more than 20,000 rows (one that every participant sorts again for themselves), a comment stays at its row number
- One hub process per room. A batch is sent and acknowledged only once stored, so a crash loses nothing a client has, but an edit reaches the others only after its write (on S3, up to the 250 ms flush)
- A session that stops (a reset room, a copy out of step, a batch too old to merge) leaves the document as it is. Your changes that are not in the shared copy are still in it, and the message says how many: save the copy before reopening, or they are lost. They are not merged back into the shared document
- The reference server has no authentication — put it behind your own auth
- A new session on the same opened document (the `collab` prop changed its user, its color or the hub's address) goes on from where the last one was. One for another `room` or `base` on that document stops with an error: open the document again for it
- Clients merge concurrent batches the same way only when they run the same version. From revision 1 on (0.23: operations that carry their content, see [XLSX and PPTX snapshots](#xlsx-and-pptx-snapshots)) the hub sees to it: a room does not mix revisions. Revision 2 (after 0.23): a workbook and a presentation keep their comment threads whole, and a copy of a slide points at the pictures it shows. Between versions of one revision, and for a hub from before revisions, it is still the deployment's to keep: a room should not mix versions from before and after 0.21
