# Roadmap

What works is in the [README](README.md). This file lists what's missing,
roughly in the order spreadsheet users miss it, and notes worth knowing
before changing the areas involved. Update it when you close or find a gap.

## Co-editing

Accounts, access, storage and the session are the host's (see
docs/embedding.md and docs/collaboration.md).

- Undo per user in shared documents (docs/collaboration.md, section 4).
- Two people adding a sheet at the same moment resyncs the second, losing
  their unconfirmed edits. Fixing it needs sheet renumbering in the engine
  or per-client sheet id ranges.

## Embedding

- `readOnly` in the host's `open` is ignored: the grid stays editable.
- `dirty` is cleared only by a save, not by undoing back to the saved state.
- A shared file the session replaces while the grid has it open isn't
  picked up: the grid keeps editing the copy it opened.

## Formulas

- Dynamic arrays: Excel 365 spills a formula that returns several values.
  Here the cell shows the first (`={1,2}`, XLOOKUP returning a row), and a
  bare range meets the formula's row or column (`=A1:A9*2`), which is what
  every file saved before dynamic arrays means. A typed `=A1:A9` therefore
  shows one value, not a spill. Multi-cell array formulas from files are
  kept as written but not recalculated.
- Missing functions include `RATE`, `NPER`, `XIRR`, `AGGREGATE`, `RAND`,
  `FILTER`, `SORT`, `UNIQUE`, `LET`, `LAMBDA`.
- Data validation lists from formulas other than a range or name (`OFFSET`,
  `INDIRECT`) list nothing; names inside custom validation formulas aren't
  resolved.

## Editing

- Tables: growing as you type beside them, Insert ▸ Table, renaming a column
  by retyping its heading, refusing to delete a heading row, filters inside
  tables.
- Filter: number and text conditions ("greater than…"), Reapply, undo of a
  filter change.
- Format Cells: Protection, indent, text rotation, fill patterns and
  gradients, double underline.
- Sort by several columns (Custom Sort); Find options (match case, whole
  cell, look in values, whole workbook).
- Fill handle: Ctrl-drag to switch copy and series, Auto Fill Options.
- Typed dates: month names (`15 Mar 2026`) and dotted dates (`17.11.2026`)
  aren't read yet; the format picker's labels use US order.

## Files

- Zip64, for very large files.
- Opening a password-protected file says so; xlsx-base can't decrypt it.
- Checked against Apache POI's 367 test spreadsheets (2026-11): every file
  opens and round-trips or is refused with an error. Their saved results
  were compared with xlsx-base's (`XLSX_BASE_CALC`). What still differs:
  - Number formats: fractions with literals between their parts
    (`#\:#/#`), scientific notation split by literals (`0|e-|0`), and `?`
    padding beside thousands separators (`?,?????????`).
  - Array formulas (`{=…}`, Ctrl+Shift+Enter) are calculated as ordinary
    formulas, so one over ranges shows `#VALUE!` (see Formulas).
  - `CELL("width", A:A)` in column A is circular here; Excel knows CELL
    reads no values.
  - Iterative calculation (a workbook that allows circular references)
    isn't supported: such formulas show `#CIRC!`.
  - A cell holding an empty string from the file reads as blank.
  - HLOOKUP's approximate match on unsorted text, SUMIF with a range as
    its condition, SUMPRODUCT of one text cell, `TEXT` under a locale
    whose separators differ from en-US.
- A 1904-date workbook keeps its date system when opened and when its file
  is reloaded; a shared copy (seeded from operations, without the file)
  counts from 1900.
- The union and intersection operators (`(A1,B2)`, `A1:B2 B1:C3`) and
  references to other workbooks (`[1]Sheet1!A1`) aren't read: such formulas
  show the result the file saved, until edited.
- A 3-D reference (`Jan:Mar!B5`) follows the sheets between its ends when
  the formula is read; renaming an end sheet doesn't rewrite it, and
  moving sheets in or out of the span takes effect when the formula is
  next edited.
- Renaming a sheet doesn't update references to it in pivot tables or
  `docProps/app.xml` (Excel tolerates the latter). Charts follow renames.
- Text typed into cells is written as inline strings; Excel moves them to the
  shared string table on its next save.
- A formula xlsx-base can't parse is written as text, since Excel would reject it.
- Pivot tables: Excel's layout for column fields without row fields, and two
  values with column fields, haven't been compared.
- A fixture saved by Excel itself, so cached values come from Excel's own
  calculation rather than the fixture script.

## Performance notes

- Recalculation memory is proportional to changed cells, never to
  dependency edges (5k running totals would otherwise hold 12.5M edges).
- Ranges are indexed by column; finding affected formulas binary-searches
  each round's changed rows. A chain of formulas each also read by many
  ranges in its column rescans that column's ranges every round; an
  interval tree would fix it if it shows up.
- Cells live in a hash map keyed by (sheet, row, col). Columnar storage
  would speed up big ranges.
- Export re-reads the original file to compare against it (about a quarter
  of the time for a 20k-row sheet); caching that comparison would help.
- Budgets in `engine/tests/perf.rs` are about 3–4× the measured time on a
  laptop; slower machines may miss the tighter ones.
