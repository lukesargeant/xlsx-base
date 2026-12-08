# Embedding protocol (`base-embed`, version 1)

How a host page (the hub) loads an editor (xlsx-base, docx-base, pptx-base) in
an iframe, hands it a file, and gets the edited file back. The host owns
storage; the editor owns editing. Neither trusts the other's messages until
the origin checks below pass.

This file is copied verbatim into each editor's `docs/embedding.md`. Change it
here first, bump `v` for breaking changes, and update all four repos.

## Origins

Each editor is served from its own origin, never the host's. Editors parse
hostile files; if one is ever tricked into running script, a separate origin
keeps it away from the host's storage of every other document.

| Role      | Dev origin                | Port |
|-----------|---------------------------|------|
| hub       | http://localhost:5300 (or 127.0.0.1) | 5300 |
| xlsx-base | http://127.0.0.1:5199     | 5199 |
| docx-base | http://127.0.0.1:5210     | 5210 |
| pptx-base | http://127.0.0.1:5220     | 5220 |

The host loads `EDITOR_ORIGIN/?embed=1` in
`<iframe sandbox="allow-scripts allow-same-origin allow-forms allow-popups allow-modals">`.
`allow-same-origin` is the editor's own origin (it needs IndexedDB for its
WebAssembly cache and undo journal); it never grants access to the host.

The editor accepts messages only from origins in its build-time allow-list
(`VITE_EMBED_ORIGINS`, comma-separated; dev default `http://127.0.0.1:5300,http://localhost:5300`; the hub runs on localhost because passkeys need a hostname),
and only from `window.parent`. Its `_headers` CSP sets
`frame-ancestors` to the same list (`'none'` when the list is empty, so a
standalone deployment can't be framed). The host accepts messages only when
`event.origin` is that editor's configured origin and `event.source` is that
iframe's `contentWindow`.

## Messages

Every message is a plain object `{ protocol: 'base-embed', v: 1, type, ... }`.
Unknown types are ignored, so either side can add optional messages without a
version bump. File bytes are `ArrayBuffer`s sent as transferables.

### Editor → host

| type           | fields                                    | when |
|----------------|-------------------------------------------|------|
| `ready`        | `formats: string[]` (e.g. `['xlsx']`), `name: string` (editor name), `version: string` | once the editor can accept `open` |
| `opened`       | `id`                                      | the file is loaded and shown |
| `error`        | `id?`, `requestId?`, `message`            | open or save failed; the editor keeps what it had |
| `dirty`        | `id`, `dirty: boolean`                    | edits since the last `saved` (or since `open`) start or are cleared by undo |
| `save-request` | `id`                                      | the user pressed Save or Ctrl/Cmd+S |
| `saved`        | `id`, `requestId`, `bytes: ArrayBuffer`   | reply to `save` |
| `title`        | `id`, `title: string`                     | optional: the document title changed in the editor |
| `closed`       | `id`                                      | reply to `close` |

### Host → editor

| type    | fields                                                         | effect |
|---------|----------------------------------------------------------------|--------|
| `open`  | `id: string`, `name: string`, `bytes: ArrayBuffer \| null`, `readOnly?: boolean` | load the file (`null` bytes: a new blank document); replaces whatever was open |
| `save`  | `id`, `requestId: string`                                      | export the current document and reply `saved` (or `error`) |
| `close` | `id`                                                           | discard state for `id` and reply `closed` |

The host sends `open` only after `ready`. Messages naming an `id` other than
the open document's are ignored.

## Sync tunnel

Optional messages (no version bump: an editor without them ignores `share`,
and a host without them ignores the rest). They let a shared document's
editor talk to the sync server through the host, which holds the sign-in
and the connection; the editor makes no network connection of its own.
What the server does with the frames is the editor's own protocol (an
editor's `docs/collaboration.md`).

| Direction      | type              | fields                 | meaning |
|----------------|-------------------|------------------------|---------|
| host → editor  | `share`           | `id`, `shared: boolean`, `name?: string` | after `opened`, and whenever it changes: the document is (or stopped being) shared, and the signed-in person's name, which the editor shows others instead of asking for one |
| editor → host  | `sync-connect`    | `id`                   | open a connection to the document's sync server, replacing any open one |
| host → editor  | `sync-open`       | `id`                   | the connection is open |
| editor → host  | `sync-send`       | `id`, `text: string`   | one text frame for the server |
| host → editor  | `sync-message`    | `id`, `text: string`   | one text frame from the server |
| editor → host  | `sync-disconnect` | `id`                   | close the connection (no reply) |
| host → editor  | `sync-close`      | `id`                   | the connection closed, failed, or was refused (the document isn't shared) |

- Frames are copied as they are; the host never parses them. Their content
  is the sync protocol of the editor's session (for xlsx-base,
  `web/src/protocol.ts`).
- One connection per document. After `sync-close` the editor may send
  `sync-connect` again (its own back-off); `share` with `shared: false`
  means it should stop.
- Either side drops a frame longer than 16 M characters.

## Behaviour in embed mode

- The editor hides its own Open, download-Save and New controls; the host
  provides them. Save in the editor's UI sends `save-request`.
- The editor does not persist the document in its own `localStorage` or
  IndexedDB (the host is the source of truth), except a crash-recovery copy it
  may offer back on the next `open` of the same `id`.
- Autosave: the host sends `save` after 2 s without a new `dirty: true`, when
  the user switches documents, and on `pagehide`. Editors must answer `save`
  in under 5 s for a 25 MB file.
- Exports keep the editor's fidelity rules: an unedited file saves
  byte-identical.
- Sharing is the host's: in embed mode the editor hides its own Share and,
  for a shared document, syncs through the tunnel above.

## Limits

25 MB per file, matching xlsx-base's server. Either side rejects larger
messages with `error` rather than trying.

## Reference implementation

`hub/src/embed.ts` (host side) and each editor's `web/src/embed.ts`. A
conformance test in the hub (`hub/test/embed.test.ts`) drives a fake editor;
each editor tests its side against a fake host.
