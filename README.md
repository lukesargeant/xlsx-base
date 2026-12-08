# xlsx-base

A spreadsheet that opens real `.xlsx` files, edits them the way Excel does,
and saves them back with everything it didn't touch left byte-for-byte as it
was. Built from scratch: a Rust calculation engine compiled to WebAssembly
and a plain TypeScript grid, served as static files.

![xlsx-base in the browser: a small budget with currency formats and totals](docs/screenshot.png)

**For builders:** if you're making something that needs a spreadsheet inside
it (an AI workflow over customers' files, a domain tool, a model reviewer),
xlsx-base is a starting point that already handles formula precedence,
number formats and the file format. No framework, two Rust dependencies, and
tests for what it does.

**For everyone else:** it runs in the browser, free, with no account. Your
workbook stays in your browser.

## What it does

- **Formulas the way Excel calculates them:** precedence quirks (`=-2^2` is
  4), coercion, `General` display, 15-digit rounding, about 120 functions
  (lookups, dates, text, statistics, finance, the …IFS family, `OFFSET`,
  `INDIRECT`, `SUBTOTAL`, array evaluation inside `SUMPRODUCT` and friends),
  defined names, structured references (`Sales[Qty]`), incremental
  recalculation, cycles shown as `#CIRC!`.
- **Faithful `.xlsx`:** opens any workbook's sheets, styles, number formats,
  merges, frozen panes, tables, notes, data validation, conditional
  formatting, charts, pivot tables and filters. Saving rewrites only what you
  changed; the test suite checks unedited files come back identical.
- **Excel's editing:** typing rules (`12%`, `$1,234`, dates), fill handle,
  AutoSum, insert and delete rows and columns with references following, sort,
  filter, find and replace, Format Cells (⌘1), number formats, fonts, fills,
  borders, alignment, wrapping, column widths, undo.
- **Co-editing, through a host:** every edit is an operation that rebases
  over other people's, so a page that embeds the grid can share a workbook
  and run its session; concurrent edits merge, and the shared copy still
  exports into the original file (see Hosting below).
- **Embeddable:** load `/?embed=1` in an iframe and open and save files from
  your own page over `postMessage` ([docs/embedding.md](docs/embedding.md)).

See [ROADMAP.md](ROADMAP.md) for what's missing.

## Run it

Needs Rust (stable, with the `wasm32-unknown-unknown` target) and Node 22+.

```bash
rustup target add wasm32-unknown-unknown
cd web && npm install && npm run dev
```

The grid opens on http://127.0.0.1:5199, as a standalone spreadsheet that keeps
the open workbook in your browser.

Tests: `npm test` (engine) and `npm run test:web` (grid) in `web/`.

## Hosting and co-editing

`web/` builds to static files (`npm run build`, then serve `web/dist` with its
`_headers`): the spreadsheet works on its own, with no server.

Storage, sharing and co-editing belong to a host page that embeds the grid
([docs/embedding.md](docs/embedding.md)) and owns accounts, storage and who
may open what. Embedded (`?embed=1`), the grid opens and saves files over
`postMessage` and syncs a shared document through the host
(`web/src/embed.ts`, `web/src/sync.ts`). The host runs a session per shared
document that orders everyone's edits and merges concurrent ones with the
engine; [docs/collaboration.md](docs/collaboration.md) says what it must do.

## Sibling editors

xlsx-base is one of three editors built the same way (a Rust engine in
WebAssembly, a plain TypeScript view, and the same embedding protocol), so a
host page can frame all three alike:

- [docx-base](https://github.com/lukesargeant/docx-base): documents (`.docx`)
- [pptx-base](https://github.com/lukesargeant/pptx-base): presentations (`.pptx`)

## License

[Apache License 2.0](LICENSE): use it, change it and sell what you build,
commercially or not, keeping the license and [NOTICE](NOTICE) with it. It
comes with no warranty, and the contributors aren't liable for how it's used.

xlsx-base is independent and not affiliated with Microsoft; Excel is Microsoft's
trademark. If you ship or sell something built on xlsx-base, checking that it
doesn't infringe anyone's copyright, trademarks or other rights (including
its name and how closely it resembles Excel) is your responsibility. See
[NOTICE](NOTICE).

## Working on it

See [CONTRIBUTING.md](CONTRIBUTING.md) to send a change and
[SECURITY.md](SECURITY.md) to report a vulnerability.
[AGENTS.md](AGENTS.md) is the guide for contributors, human or AI: the layout,
the commands and the rules that keep files faithful.
[docs/collaboration.md](docs/collaboration.md) describes the operations and
the co-editing protocol.
