# Collaboration: operations, ordering, conflicts

Several people can edit one workbook at once. Every edit is an
**operation**; a session the host runs (one per shared document) puts
everyone's operations in order and shares them, and each copy rebases its
own unconfirmed ones over the rest. xlsx-base provides the operations, the
engine's rebase, the wire protocol and the client; the session is the
host's, and this doc is what it must do.

The core is in `engine/src/ops.rs` (tests: `engine/tests/ops.rs`): the `Op`
enum, its JSON, `Workbook::apply`, `Workbook::apply_settled`, `snapshot` and
`rebase`.

## 1. Every way the workbook changes today

| Where (web/src/main.ts) | Engine call | Operation |
|---|---|---|
| `change()`: typing, paste, fill, clear, the format picker, undo/redo of cell steps | `set_formats`, then `set_cells` (with `infer` for typing) | `set_formats`, then `set_cells` |
| `restructure()`: insert/delete rows or columns, undo of inserts | `restructure` | `insert` / `delete` |
| `applyLines()`: resize, autofit, hide/unhide, their undo | `set_sizes`, `set_hidden` | `set_sizes`, `set_hidden` |
| `addSheet`, `renameSheet`, `deleteSheet`, `moveSheet` | the same names | `add_sheet`, `rename_sheet`, `delete_sheet`, `move_sheet` |
| `load()`: restoring a saved sheet | `restore_sheets`, `restore_structure_log`, `set_default_size`, `set_sizes`, `set_hidden`, then `change()` | a snapshot (section 7) |
| `importXlsx()` | `import_xlsx` | not an operation: the file is the document's **baseline** (section 6) |

## 2. The operations

Each is one JSON object with a version `v` and a name `op`. Indexes are zero-based.
A reader rejects any other `v`, unknown names and missing or mistyped fields.
It ignores fields it doesn't know, so an optional field can be added within a
version. Changing what a field means needs a new version.

```jsonc
{"v":1,"op":"set_cells","sheet":0,"cells":[[1,2,"=A1*2"],[3,0,""]],"infer":false}   // "" empties
{"v":1,"op":"set_formats","sheet":0,"cells":[[1,2,"0.00%"],[3,0,""]]}                 // "" = General
{"v":1,"op":"insert","sheet":0,"axis":"rows","at":4,"count":2}                        // or "cols"
{"v":1,"op":"delete","sheet":0,"axis":"cols","at":1,"count":1}
{"v":1,"op":"set_sizes","sheet":0,"axis":"cols","sizes":[[2,20.5],[3,null]]}          // null = default
{"v":1,"op":"set_hidden","sheet":0,"axis":"rows","lines":[[5,true],[6,false]]}
{"v":1,"op":"set_default_size","sheet":0,"axis":"rows","size":18}
{"v":1,"op":"set_styles","sheet":0,"cells":[[1,2,"{\"b\":1,\"fill\":\"#FFC000\"}"],[3,0,""]]} // style.rs JSON; "" = default
{"v":1,"op":"merge","sheet":0,"area":[0,0,1,3]}                                    // [top, left, bottom, right]
{"v":1,"op":"unmerge","sheet":0,"areas":[[0,0,1,3]]}                               // exactly these merged areas
{"v":1,"op":"set_merges","sheet":0,"merges":[[0,0,1,3]]}                          // settled inserts/deletes, snapshots
{"v":1,"op":"set_frozen","sheet":0,"rows":1,"cols":0}                             // 0, 0 unfreezes
{"v":1,"op":"set_cond_formats","sheet":0,"rules":[{"sqref":"A1:A9","type":"cellIs","op":"greaterThan","f":["5"],"fmt":{"fill":"#FFC7CE"}}]}  // a sheet's whole list, highest priority first (rule JSON: engine/src/cf.rs)
{"v":1,"op":"add_sheet","id":2,"name":"Sheet3"}
{"v":1,"op":"rename_sheet","id":1,"from":"Data","name":"Q1 Sales"}
{"v":1,"op":"delete_sheet","id":1,"name":"Q1 Sales"}
{"v":1,"op":"move_sheet","id":1,"to":0}
{"v":1,"op":"set_validations","sheet":0,"rules":[{"sqref":"B2:B9","type":"list","formula1":"\"Yes,No\"","showErrorMessage":true}]}  // a sheet's whole rule list; [] clears
{"v":1,"op":"create_pivot","pivot":{…model…},"output":{"table":[2,0,6,1],"filters":null,"cells":[[2,0,"Row Labels",""],…]}}
{"v":1,"op":"set_pivot","pivot":{…model…},"output":{…}}                            // a changed layout, or a settled refresh
{"v":1,"op":"refresh_pivot","sheet":1,"name":"PivotTable1"}                        // local only: settles to set_pivot
{"v":1,"op":"delete_pivot","sheet":1,"name":"PivotTable1"}
// Snapshot-only, never sent by an editing client:
{"v":1,"op":"restore_sheets","sheets":[[0,"Sheet1"],[3,"Data"]],"next":5}             // replaces the workbook; next: the next sheet id
{"v":1,"op":"restore_log","log":[[0,"rows","insert",4,2]]}
{"v":1,"op":"restore_names","names":[["Fruits",null,"Lists!$A$1:$A$4"],["Local",0,"$B$1"]]}  // defined names, read from the file
// Charts (engine/src/chart.rs). An anchor is {"type":"two","from":[col,colOff,row,rowOff],"to":[…]},
// {"type":"one","from":[…],"ext":[cx,cy]} or {"type":"abs","pos":[x,y],"ext":[cx,cy]}, offsets in EMU.
{"v":1,"op":"add_chart","sheet":0,"chart":{"id":"c1","name":"","anchor":{…},"kind":"column","grouping":"clustered",
  "markers":false,"title":null,"auto_title":true,"legend":"b","cat_title":null,"val_title":null,
  "series":[{"name":{"f":"Sheet1!$B$1","num":false,"cache":[]},"cat":{…},"val":{…}}]}}
{"v":1,"op":"set_chart","sheet":0,"id":"c1","props":{"title":"Q1","legend":null}}       // only the fields given change
{"v":1,"op":"move_chart","sheet":0,"id":"c1","anchor":{…}}
{"v":1,"op":"delete_chart","sheet":0,"id":"c1"}
```

A validation rule's fields are listed in `engine/src/validation.rs`
(`rule_json`); omitted ones take the file format's defaults. Rules move over
inserts and deletes like formats (their areas) and formulas (their
references), and an insert or delete is settled with the rules it moved.
Two people setting one sheet's rules: the later wins.

Sizes are column widths in Excel's units and row heights in points, as in the
engine. `add_sheet` carries the id the workbook will allocate. `rename_sheet`
and `delete_sheet` carry the sheet's current name. This keeps each operation
self-contained: rebasing and undo need no workbook, and `apply` refuses
an operation whose names don't match (a sign that copies have drifted).

**Settled operations.** Three changes read the cells around them, which
someone else may be changing at the same moment. On the wire they are sent
with what the workbook filled in, written out (`Workbook::apply_settled`):

- Typed entries infer formats (`12%`, or a formula taking the format of the
  cell it reads). These are sent as `set_formats` with the inferred codes,
  then `set_cells` with `infer:false`.
- Inserted lines copy the size and the cells' formatting of the line before
  them. An insert is followed by `set_sizes` for the new lines and
  `set_formats` / `set_styles` for the new cells. Applying someone else's
  insert only moves cells (`restructure_moving_only`): the copy arrives with it.
- An insert or delete rewrites formulas, and a range at the edge of the moved
  lines comes out differently depending on which of two concurrent edits
  lands first. (Inserting just past a range's end doesn't widen it, as in
  Excel.) So it is followed by `set_cells` with every formula it rewrote.

- For the same reason an insert or delete is followed by `set_merges` and
  `set_frozen` with what the sheet has afterwards. Rows inserted inside a
  merged area someone else is deleting keep the merge alive on one side only;
  the later list in server order settles it. A settled list takes in a
  concurrent `merge` or `unmerge`, whichever lands first, so someone's
  insert never undoes someone else's merge.

The convergence test found the last three, and it fails if settling is turned off.

**Merges** are edited with `merge` (overlapped merges go, as in Excel) and
`unmerge` of exact areas, worked out by the client from what the selection
touches. Exact areas make concurrent edits simple: an area someone else has
already replaced isn't there to unmerge. Of two overlapping merges, the later
in server order stands. Merging doesn't clear the covered cells; the grid sends
a `set_cells` with it, so undo can bring them back. Styles behave like formats:
per cell, the later write wins.
**Pivot tables** (`engine/src/pivot/op.rs`, tests in `engine/tests/pivot_ops.rs`).
A pivot's cells are computed from its source, which someone else may be
editing at the same moment: a refresh made before their edit lands in one
copy and after it in another would leave the copies showing different
totals. So pivot operations are settled with their output: `create_pivot`
and `set_pivot` carry the model (with its items as refreshed) and the cells
they wrote, and a `refresh_pivot` is sent as the `set_pivot` it amounts to.
Every copy shows what the person who refreshed saw, which is also how a pivot
behaves in Excel: it shows its source as of its last refresh. The cost is the
output on the wire, which is small (a summary), not the source.
Rules: typing or formatting made at the same time as a pivot was laid out
over those cells is dropped (the pivot wins either way, and typing into a
pivot is refused); of two changes to one pivot the later wins; anything for a
pivot someone deleted is dropped; a delete of a pivot already gone does
nothing. Inserts and deletes move a pivot and its source as ranges; deleting
its top-left cell's row or column deletes it (the grid refuses such deletes,
as Excel does, but one can arrive from someone who hadn't seen the pivot).
Creating isn't optimistic, like adding a sheet: two new "PivotTable2"s, or
overlapping pivots, can't be reconciled on a client. Number formats are set
only inside a pivot's areas: cells it stops covering (it shrank, or was
deleted) keep theirs, so a concurrent format edit there lands the same in
every order.

Cost: an insert above 100k formulas sends 100k cells. The follow-up is for the
server to ask for formula text only when edits were concurrent (section 9).

## 3. Ordering

The Durable Object holds the document's **sequence number**. Every accepted
batch gets the next one. Messages:

```jsonc
// client → server: one user action, applied all-or-nothing
{"client":"c7","batch":42,"base":1017,"ops":[…]}
// server → everyone (the sender sees it as its acknowledgement)
{"seq":1018,"client":"c7","batch":42,"ops":[…rebased…]}
// server → sender only, when nothing is left after rebasing or applying fails
{"rejected":42,"reason":"There's already a sheet called Q1"}
```

`base` is the last `seq` the client had applied when it made the batch.
The server rebases `ops` over every batch since `base` from *other* clients,
using `rebase(ops, since, …).0`. It skips the sender's own batches, because
the client made these ops after them. Then it applies the result to its own
workbook. If that fails, it rejects the batch. If it succeeds, it appends the
result to the log and broadcasts it.

**The client applies its own edits at once** (optimistically) and keeps them,
in order, as *pending* until acknowledged:

1. On a local action: settle it, apply it, append it to pending, send it.
2. On a broadcast from someone else: `(pending', theirs') = rebase(pending, theirs)`.
   Apply `theirs'` locally and keep `pending'`. The server will order the
   other person's edits before ours, and `theirs'` is what makes our copy
   match that order.
3. On its own acknowledgement: drop that batch from the front of pending.
   The server's rebased version is already matched by step 2.
4. On a rejection, or an error from `rebase` or `apply`: discard local state
   and catch up from a snapshot (section 7).

`rebase` is tested to converge: for every pair from a set of cell, format,
size, hidden, insert and delete edits (and mixed lists), the server's order
and the client's order give the same inputs, formats, values, sizes and
sheets, and logs that map the file's rows and columns the same way.

**Sheet operations aren't optimistic** (`Op::optimistic`). Adding, renaming,
deleting and moving sheets wait for the server's answer. They are rare.
A clash (two new sheets wanting the same id, two renames to the same name)
can't be resolved on the client without renumbering its sheets. A tab that
appears 50 ms later is acceptable.

As a backstop, the server can include a hash of its state every N batches.
A client whose hash differs reloads from a snapshot. This is a follow-up.

## 4. Undo, per user

Each person undoes only their own edits, which is what a shared document needs.
I couldn't check what Excel does here.

- When the client applies a local action it records the **inverse**. For
  cells, `set_formats` and `set_cells` with the before-values (what
  `history` already keeps). For lines, `set_sizes` and `set_hidden` with the
  before-values. For an insert, the matching delete.
- The undo stack holds inverses, not snapshots. Every operation that lands
  later, someone else's or one's own, rebases each entry on the stack
  (`rebase(stack_entry, later)`), so an undo still means the same cells
  after an insert above them. An entry that rebases to nothing (its sheet
  was deleted, its rows removed) is dropped.
- Undo sends the inverse as a new batch. It is ordered and rebased like
  any edit. If someone else has since changed a cell, undo restores *our*
  before-value over theirs. This is the plain rule and the same as typing it
  back. A friendlier version would skip cells changed by others since.
- As today, deletes of rows, columns and sheets, and renames, clear the
  user's own stack (their `#REF!`s can't be put back without a snapshot).

## 5. Conflicts in practice

Microsoft's co-authoring help says that when two people change the same thing,
the last change saved generally wins, with some exceptions. I couldn't check
the other Excel details below, so they're marked as such.

| Situation | Rule | Excel |
|---|---|---|
| **Two people type in one cell** | The later one in server order wins. The earlier one's client gets the later value. Inputs and formats are per cell, so A typing a value and B setting its format both stand. | Last change wins ([Microsoft](https://support.microsoft.com/office/7152aa8b-b791-414c-a3bb-3024e46fb104)) |
| **Rows inserted while someone edits below** | The edit follows its cell: typing in A10 while 3 rows go in above lands in A13, and the formula's references move too (`=A3+A9` → `=A6+A12`). An edit in rows someone deleted is dropped, and references into them become `#REF!`. Two inserts at one row both happen, the earlier one in server order on top. A delete with rows inserted inside it at the same moment deletes them too (keeping them diverged once a third edit was in flight; see below). | Same intent; Excel's exact rules not checked |
| **A rename while a formula is being typed** | The formula is committed with the old name; the server (or the rebasing client) rewrites it to the new one (`=Data!A1` → `='Q1 Sales'!A1`). The grid should also rewrite the open editor's text when a rename arrives, so the person sees the new name before committing. If two sheets are renamed to the same name, the later rename is refused. If one sheet is renamed twice, the later wins. | Not checked |
| **A sheet deleted while someone is on it** | Their pending and later edits to that sheet are dropped, and formulas they type elsewhere that point at it become `#REF!`, as after a delete. The grid moves them to the neighbouring tab and says who deleted it. Their undo entries for that sheet go. | Not checked |
| Two people add a sheet | The server gives the later one the next id and a free name (`Sheet2 (2)`, as Excel names copies). | — |

## 6. Export, the baseline and the structure log

A document starts from a **baseline**: an uploaded `.xlsx` (stored as is in
R2), or nothing for a new workbook. Export needs two things.

- **The baseline file**, to keep every unedited part byte-identical, as
  today. The Durable Object stores its R2 key and hash, and clients fetch
  it once and keep it in IndexedDB as they do now (`source.ts`).
- **The structure log since the baseline**, so moved cells are matched to
  their XML. Replaying `insert`/`delete` operations rebuilds it, because
  `restructure` appends to it. Snapshots carry it as `restore_log`.

The server's log is the definitive one. A client that rebased may list the
same moves in a different order (tested to map every row and column the
same), so an export made in a client is still faithful. "Save to the file"
should run on the server, or in a client that has no pending edits, so the
result reflects only confirmed edits.

Replacing the baseline (someone uploads a new version) starts a new
document history: snapshot, new baseline key, log reset.

**Share** (built): with an opened file, the grid uploads it as a form
(`file`, `name`, `snapshot`) to `PUT /docs/:id/baseline`. The snapshot is the
sharer's workbook, with their edits since opening and the structure log that
matches its cells to the file, so the document starts exactly where the
sharer was; the file must still import, and a snapshot that doesn't apply is
refused. Everyone's welcome carries `baseline: {hash, size, seq, name}`; the
grid fetches the file once, keeps it in IndexedDB by its hash, and sets it as
the source, so every copy's export writes into the original file (checked:
two tabs exported identical bytes, equal to the file before any edit). A new
workbook is still shared as operations (`seedOps`), with no baseline.

## 7. What the Durable Object stores, and catching up

- **Operation log:** `seq → {client, batch, ops JSON}` in the Durable
  Object's SQLite storage. Batches are small, and a day of heavy editing is
  thousands of rows.
- **Snapshots:** every ~500 batches or ~1 MB of log, `snapshot(&workbook)` is
  saved as JSON together with its `seq`. A snapshot is just operations: it
  starts `restore_sheets`, then `restore_log`, default sizes, sizes, hidden
  lines, formats, defined names and validation rules, and every sheet's inputs. Large ones go to R2 and the
  Durable Object stores the key. Log entries older than the snapshot before
  last can be pruned. The baseline plus a snapshot always suffices.
- **The server's own workbook** in memory, built from the newest snapshot
  plus the log after it when the object wakes. The server needs it to
  apply, reject and snapshot. The engine is the same Rust, built for
  workers' WebAssembly.

A **newcomer**, or a client catching up after being offline or rejected,
asks with the last `seq` it has:

- If that `seq` is still in the log, it gets the batches after it.
- Otherwise it gets the newest snapshot and the batches after it.
  It applies them in order. Snapshot operations replace whatever it had.
- Clients keep their copy in IndexedDB with its `seq`. A reopened tab only
  fetches what it missed. Unsent pending batches are resent with their
  original `base`, and the server rebases them like any late batch.

## 8. Adding a feature from here

A new kind of change (cell styles, merges, charts, conditional formatting):

1. Add an `Op` variant with its JSON (and a round-trip test).
2. `apply` it through the workbook's public methods.
3. Teach `transform` how it moves over inserts, deletes and sheet deletes.
   If it names cells or ranges, it shifts like `set_formats`. If two
   people can write the same thing, the later one wins. If it reads
   surrounding state, settle it.
4. Add it to the convergence test's lists.

## 9. Follow-ups

Things `apply` and `rebase` need that the workbook doesn't expose yet. They
were left out because other sessions are changing `workbook.rs` right now.

- ~~**Sheet ids after a restore.**~~ Done: `restore_sheets` carries `"next"`
  (optional, so older snapshots still read), and the browser saves it too.
- **`add_sheet_with_id`.** With it, `apply` can check the id before
  changing anything (now a mismatched add is undone, but the id is used up),
  and sheet ids could come from per-client ranges, so adding a sheet could
  become optimistic.
- **Names at each step.** `rebase` resolves sheet names with one lookup,
  the server's current one. If a sheet is renamed *after* an insert in the
  same span of batches, a formula naming it by its old name isn't adjusted
  for that insert. The server can keep the sheet list per `seq` and resolve
  against the right one.
- **Formula text only when needed.** Settled inserts and deletes always
  carry the formulas they rewrote. The server could request them only when
  an insert or delete was concurrent with another on the same sheet and
  axis.
- **Size runs.** `set_sizes` lists every line. A whole-column width (16,384
  entries) or a big insert's heights would be smaller as runs.
- A formula that names a sheet that doesn't exist yet stays `#REF!` in a
  copy where the sheet was added after it, and resolves in one where it
  already existed. Re-parsing formulas that name a sheet when it's added
  fixes that.
- Inverse operations as a helper (`Op::inverse(&self, &Workbook)`), for
  undo, and the state hash for drift checks.

## 10. The session and the client, as built

xlsx-base has no server of its own. The host that embeds the grid runs the
session and owns accounts, storage and access; the grid syncs through the
host (docs/embedding.md, "Sync tunnel").

**Session.** The session this protocol was built and tested with is a
Cloudflare Durable Object per document (SQLite storage, WebSocket
Hibernation API) that runs this engine's WebAssembly build and imports
`web/src/protocol.ts`. It takes the socket (messages in
`web/src/protocol.ts`) and the shared `.xlsx` (`PUT` to start the document
from, `GET` to fetch it). The host checks who may connect; the session
trusts whoever reaches it. Any server that does what this section says
works.

It keeps `meta` (seq, epoch, baseline), `log` (`seq → client,
batch, ops`), `snapshots` and `clients` (each client's last batch, so a
resend after a lost acknowledgement isn't applied twice) in SQLite. Texts
longer than 600k characters are split across rows (SQLite rows hold 2 MB);
large snapshots in R2 are left for when a document needs it. The workbook is
built lazily from the newest snapshot plus the log after it, so waking from
hibernation, or a failed apply, rebuilds it. Snapshots every 500 batches or
1 MB of log; the newest two are kept and the log before the older is pruned.

The shared file is stored content-addressed (by its SHA-256), so a client
that fetched it just before a replace still gets the copy it asked for. The session imports it with the engine, which starts a
new history: the log and snapshots go, the import becomes the snapshot at the
next seq (the new `epoch`; nobody can catch up across it), and every client
gets a fresh copy. The host gives editors the file itself, so their exports
keep its unedited parts.

When the host stops sharing, the session deletes the document's storage and
files and tells everyone connected, or connecting later, `{gone}`.

**Protocol, as built** (section 3, with these differences):

- `hello {client, last, name}` opens every connection; `last: null` asks for
  a snapshot. `welcome` answers with the batches after `last`, or a snapshot
  (the session's current workbook) when those are gone or more than 2,000.
- A batch whose ops all rebase away (its sheet was deleted) is answered
  `{acked}` to the sender, with no seq, instead of rejected: that's ordinary
  concurrency, not drift, and a rejection costs the client a snapshot.
- `rejected` means applying failed in the session (drift, or a malformed or
  snapshot-only op): the client resyncs.
- **One batch in flight per client.** The session rebases over others'
  batches since `base` and skips the sender's own; that's only exact if the
  sender had nothing unconfirmed when it made the batch. So the client sends
  its next batch after the previous one is acknowledged, merging everything
  typed meanwhile into it.
- **Sheet operations are pending like any edit**, not held back: the grid
  applies every edit through `commit`. When two clash (two new sheets
  wanting one id, two renames to one name), the other person's no longer
  applies on top of ours, and the client resyncs, losing its unconfirmed
  edits. Rare; `add_sheet_with_id` from per-client id ranges (section 9)
  removes it.
- **Drift check.** When edits go quiet (an alarm 2 s after the last batch)
  and every 50 batches, the session sends `{check: {seq, hash}}`: a hash of
  its snapshot without the structure log (whose order may differ). A client
  at that seq with nothing pending compares and resyncs on a mismatch. This
  is a backstop: the random tests require every run to converge without it.
- **Formula follow-ups.** Moving references by an insert or delete isn't the
  same in every order at the edges of ranges (inserting at a range's last
  line widens it, just past its end doesn't, and a delete can turn one into
  the other). A sender settles the formulas it knew; formulas someone else
  typed meanwhile it couldn't. So the session applies each batch in server
  mode (`apply_ops` with settle 2, `Engine.applyOpsAsServer`), which reports
  every formula a move in the batch rewrote that the batch didn't set, and
  sends those as a batch of its own (client id `server`, reserved) right
  after. Every copy, the sender's included, takes the session's text. Found
  by the random runs (seeds 93 and 104); `three_way_edits_converge` in
  `engine/tests/ops.rs` covers the transform side.
- **Presence**: `presence {sheet, row, col}` is relayed with the sender's
  id and name (the host's signed-in name), kept in the socket's attachment so
  it survives hibernation and a newcomer is told everyone's; `left` when a
  client's last socket closes. Never logged.

**Client** (`web/src/sync.ts`; its header comment is the interface). The grid
calls `sync.sent(ops)` from `onLocalOps` with edits it has already applied;
sync plays others' (rebased) ops and snapshots through the `apply` callback
(the grid's `applyRemote`). The transport is the host's (`embed.tunnel()`);
sync reconnects with exponential backoff and jitter. Nothing is persisted
in the editor: a copy that comes back after its page reloads starts from
the session's snapshot.

**Tests:** `web/src/sync.test.ts` runs the client against an in-memory
session that orders batches as this section says; `engine/tests/ops.rs`
checks that every pair of operations converges.

**Left to do:**

- Undo per user (section 4): inverses rebased over later batches.
- Snapshots stored outside the session's database when they outgrow it;
  the session's own export ("save to the file" from confirmed state, section 6).
