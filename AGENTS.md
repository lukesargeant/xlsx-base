# Working on xlsx-base

xlsx-base is a spreadsheet that opens real `.xlsx` files, edits them with Excel's
semantics, and saves them with everything unedited intact. This file is the
guide for anyone changing it, human or agent. [ROADMAP.md](ROADMAP.md) lists
what's missing; update it when you finish or find something.

## Layout

```
engine/            Rust (stable, edition 2021). Deps: miniz_oxide, quick-xml only.
  src/value.rs       Values, Excel coercion, typed-entry parsing (12%, $1,234, dates)
  src/format.rs      Excel "General" display
  src/numfmt.rs      Number format codes, 1900 date system (phantom 1900-02-29)
  src/style.rs       Cell styles: JSON shape, theme/tint colors, styles.xml in and out
  src/parse.rs       Tokenizer, Pratt parser, reference shifting, _xlfn. prefixes, StructEdit/adjust_refs
  src/eval.rs        Operators, functions, array evaluation; eval_more.rs: the rest of the functions
  src/workbook.rs    Sheets (stable ids), cells, dependency graph, recalculation, the structure log,
                     sizes, hidden lines, merges, frozen panes, volatile cells, tables and filters
  src/filter.rs      AutoFilter: model, hidden rows, dropdown values, <autoFilter> in and out
  src/structured.rs  Tables and structured references (Sales[Qty]) resolved to ranges
  src/validation.rs  Data validation and defined names
  src/cf.rs          Conditional formatting (main and x14 rules), evaluation, export
  src/chart.rs       Charts: model, anchors, live series; chart_xml.rs: drawing and chart parts
  src/pivot.rs       Pivot tables; pivot/compute.rs layouts, pivot/xlsx.rs parts, pivot/op.rs operations
  src/ops.rs         Every change as versioned JSON: apply, settle, snapshot, rebase (docs/collaboration.md)
  src/xlsx.rs        Import (follows relationships; never assumes part names)
  src/xlsx_write.rs  Export: diff against the source file, rewrite only what changed
  src/sheet_parts.rs Tables, notes and threaded comments follow inserts and deletes on export
  src/package.rs     Adding, replacing and dropping parts with their relationships and content types
  src/zip.rs         Zip reader/writer; copies unchanged entries' compressed bytes verbatim
  src/ffi.rs         WebAssembly interface (hand-rolled bytes + JSON, no wasm-bindgen)
  tests/             One file per area; fixtures/ holds .xlsx files and make_fixtures.py
web/               TypeScript + Vite, no framework
  src/main.ts        The grid: virtualized rendering, editing, clipboard, undo, ribbon, open/save
  src/engine.ts      Wrapper over the WebAssembly exports
  src/ops.ts         Operation types; every edit goes through commit(ops)
  src/sync.ts        Co-editing client (protocol.ts messages), over a transport the host gives
  src/embed.ts       Embed mode (?embed=1): a host page opens and saves files over postMessage,
                     and carries sync frames for shared documents (`tunnel()`, a sync transport)
  src/*.ts           One module per feature (cf, charts, pivot, validation, formatCells, fill, …),
                     with pure logic in unit-tested modules (*.test.ts)
  public/_headers    Security headers for the deployed grid (strict CSP)
docs/collaboration.md  Operations and the multiplayer protocol
docs/embedding.md      The base-embed protocol for hosting the grid in another page
```

## Commands

From `web/`:

```bash
npm run dev       # builds the engine to WebAssembly, serves http://127.0.0.1:5199
npm test          # Rust tests
npm run test:web  # TypeScript unit tests (Vitest; builds the engine first)
npm run perf      # opt-in performance budgets, single-threaded
npm run build     # type-check and build web/dist
npx tsc --noEmit
```

xlsx-base deploys nothing itself: `web/dist` is static files. Sharing,
storage and the co-editing session are the host's
([docs/collaboration.md](docs/collaboration.md) says what the session does).

From `engine/`: `cargo clippy --all-targets -- -D warnings` must pass.
`XLSX_BASE_FILES=<folder> cargo test --release --test external -- --ignored --nocapture`
runs every `.xlsx` or `.xlsm` in a folder and reports each one: refused with an
error, or opened, saved unchanged, edited and reopened. Panics,
hangs and anything else fail the run. Apache POI's `test-data/spreadsheet`
(Apache-2.0, includes fuzzed files) is a good collection; run it before
changing import or export. Add `XLSX_BASE_CALC=1` (or a number of lines per
file) to list formulas whose result here differs from the one the file
saved; run it after changing the parser, functions or number formats, and
keep ROADMAP.md's list of known differences current.

CI (`.github/workflows/ci.yml`) runs all of these on every push and pull
request; actions are pinned to commits and Dependabot keeps them current.

## Rules

- **Every feature lands with tests.** Engine behaviour in Rust; anything
  that touches files gets fixture tests that re-import what was written.
- **Fidelity is the product.** Export keeps unedited parts byte-identical
  and unedited cells' XML untouched;
  `exporting_an_unedited_file_returns_it_unchanged` must always pass.
- **Excel semantics win** over tidy ones: precedence, coercion, `General`
  display, 15-digit rounding, typing rules. Comment where Excel is odd.
- **Sheet ids map to the file:** the n-th imported worksheet gets id n, ids
  are never reused, and export relies on it.
- **Positions map to the file through the structure log:** inserts and
  deletes are logged, and export maps the file's cells through the log.
  Anything new that names cells in a sheet part must be adjusted in
  `adjust_sheet_extras`.
- **Every edit is an operation** (`ops.rs`, `web/src/ops.ts`) so undo and
  multiplayer get it for free. A new operation needs JSON, apply, rebase and
  a place in the convergence test (`engine/tests/ops.rs`).
- **Performance:** budgets live in `engine/tests/perf.rs`. Keep recalculation
  memory proportional to changed cells, never to dependency edges.
- **Untrusted input:** files and other people's operations are hostile until
  checked. Strings that reach HTML are escaped; strings that reach CSS
  (colors, alignment, fonts) are limited to known values in the engine
  (`style.rs`) and again in the grid (`safeLook`). Don't add inline scripts:
  the deployed CSP forbids them.
- **Dependencies:** keep the toolchain and packages current; add new ones
  only when they earn their place.
- Comments say why, not what. Write for a reader new to the code.

## Checking in a browser

The app keeps the open workbook in `localStorage['xlsx-base:v1']` and opened
files in IndexedDB (`xlsx-base`). Use a separate browser profile or origin for
tests, or back those up first and restore them after. Avoid real downloads
in automated checks: intercept `HTMLAnchorElement.prototype.click`. Dev builds
expose `window.xlsxBase` for inspecting operations.

Embedded (`?embed=1`), the grid stores nothing of its own and accepts
messages only from `VITE_EMBED_ORIGINS` (dev default `http://127.0.0.1:5300,http://localhost:5300`);
the build writes the same list into `frame-ancestors`. To check it, serve a
host page from an allowed origin that frames `/?embed=1` and drives the
messages in `docs/embedding.md`.

## Checking in Excel

Changes to export should be opened in Excel before they ship: a file Excel
has to repair is a bug, even if xlsx-base reads it back. Save exports from the
tests with `XLSX_BASE_EXPORT_DIR=<dir> cargo test --test export` (or the test
file you changed), open each one in Excel, and compare values after a full
recalculation. Note in ROADMAP.md what was checked and in which version.
Hand-written fixtures need complete parts: a theme without its font and
format schemes makes Excel refuse the file.

## Fixtures

`engine/tests/fixtures/make_fixtures.py` (standard library only) writes the
`.xlsx` fixtures in Excel's XML shapes, with cached values so tests compare
xlsx-base's recalculation with the file's. Regenerate after editing it, but
commit only the fixtures you meant to change (zip timestamps change every
run).
