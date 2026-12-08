// The editor's side of the base-embed protocol (docs/embedding.md): a host
// page loads the editor in an iframe, hands it a file, and gets the edited
// file back. Messages are accepted only from the parent window and only
// from an allowed origin; everything in them is checked before use.

export const PROTOCOL = 'base-embed';
export const VERSION = 1;
/** Files and saves larger than this are refused, matching the protocol's limit. */
export const MAX_BYTES = 25 * 1024 * 1024;
/** Longest sync frame carried through the host either way, in characters. */
export const MAX_SYNC_CHARS = 16 * 1024 * 1024;

import type { Connect } from './sync';

/** What the embed layer needs from the editor. */
export interface Editor {
  /** Load a file (null: a blank document). Throws if it can't; the editor keeps what it had. */
  open(bytes: Uint8Array | null, name: string, readOnly: boolean): void;
  /** The current document as bytes. */
  save(): Uint8Array;
  /** The bytes were handed to the host: there are no unsaved edits now. */
  saved(): void;
  /** Forget the document. */
  close(): void;
  /**
   * The host says the open document is shared (or no longer is). A shared
   * document syncs through `Embed.tunnel()` instead of a socket of its own.
   * `name` is the signed-in person's name, to show others, when the host has one.
   */
  share?(shared: boolean, name?: string): void;
}

/** The parts of `window` the protocol uses, so tests can pass a fake. */
export interface Win {
  parent: { postMessage(message: unknown, targetOrigin: string, transfer?: Transferable[]): void };
  addEventListener(type: 'message', listener: (e: { origin: string; source: unknown; data: unknown }) => void): void;
}

export interface Embed {
  /** Tell the host whether there are unsaved edits (sent only when it changes). */
  dirty(dirty: boolean): void;
  /** The user asked to save. */
  saveRequest(): void;
  /** The id of the open document, if any. */
  current(): string | null;
  /**
   * A sync transport through the host (protocol "Sync tunnel"), for the
   * document open now. Each call is a new connection that replaces the last;
   * the replaced one hears nothing more.
   */
  tunnel(): Connect;
}

type Msg = Record<string, unknown>;

export function startEmbed(win: Win, origins: string[], editor: Editor, info: { name: string; version: string; formats: string[] }): Embed {
  let host: string | null = null;
  let id: string | null = null;
  let lastDirty = false;
  /** The live tunnel connection's handlers, and the document it's for. */
  let link: { doc: string; on: Parameters<Connect>[0] } | null = null;
  const send = (type: string, fields: Msg = {}, transfer?: Transferable[]) => {
    const msg = { protocol: PROTOCOL, v: VERSION, type, ...fields };
    // Until the host has spoken we don't know which allowed origin it is;
    // postMessage drops a message whose target origin doesn't match.
    for (const o of host ? [host] : origins) win.parent.postMessage(msg, o, transfer);
  };
  const str = (v: unknown, max = 1024): v is string => typeof v === 'string' && v.length > 0 && v.length <= max;

  win.addEventListener('message', (e) => {
    if (!origins.includes(e.origin) || e.source !== win.parent) return;
    const d = e.data as Msg | null;
    if (!d || typeof d !== 'object' || d.protocol !== PROTOCOL || d.v !== VERSION) return;
    host = e.origin;
    switch (d.type) {
      case 'open': {
        if (!str(d.id)) return;
        const name = typeof d.name === 'string' ? d.name.slice(0, 255) : '';
        const bytes = d.bytes;
        if (bytes !== null && !(bytes instanceof ArrayBuffer)) return send('error', { id: d.id, message: 'bytes must be an ArrayBuffer or null' });
        if (bytes && bytes.byteLength > MAX_BYTES) return send('error', { id: d.id, message: 'The file is larger than 25 MB.' });
        try {
          editor.open(bytes ? new Uint8Array(bytes) : null, name, d.readOnly === true);
        } catch (err) {
          return send('error', { id: d.id, message: err instanceof Error ? err.message : String(err) });
        }
        id = d.id;
        lastDirty = false;
        link = null;
        return send('opened', { id });
      }
      case 'save': {
        if (d.id !== id || !id || !str(d.requestId)) return;
        let bytes: Uint8Array;
        try {
          bytes = editor.save();
        } catch (err) {
          return send('error', { id, requestId: d.requestId, message: err instanceof Error ? err.message : String(err) });
        }
        if (bytes.byteLength > MAX_BYTES) return send('error', { id, requestId: d.requestId, message: 'The document is larger than 25 MB.' });
        const buf = bytes.buffer.byteLength === bytes.byteLength && bytes.byteOffset === 0 ? (bytes.buffer as ArrayBuffer) : (bytes.slice().buffer as ArrayBuffer);
        editor.saved();
        send('saved', { id, requestId: d.requestId, bytes: buf }, [buf]);
        if (lastDirty) {
          lastDirty = false;
          send('dirty', { id, dirty: false });
        }
        return;
      }
      case 'close': {
        if (d.id !== id || !id) return;
        editor.close();
        const closed = id;
        id = null;
        link = null;
        lastDirty = false;
        return send('closed', { id: closed });
      }
      case 'share':
        if (d.id !== id || !id || typeof d.shared !== 'boolean') return;
        return editor.share?.(d.shared, typeof d.name === 'string' && d.name.trim() ? d.name.trim().slice(0, 80) : undefined);
      case 'sync-open':
        if (link && d.id === link.doc && d.id === id) link.on.open();
        return;
      case 'sync-message':
        if (link && d.id === link.doc && d.id === id && typeof d.text === 'string' && d.text.length <= MAX_SYNC_CHARS) link.on.message(d.text);
        return;
      case 'sync-close': {
        if (!link || d.id !== link.doc) return;
        const on = link.on;
        link = null;
        return on.close();
      }
      default:
        // Unknown types are ignored, so either side can add optional messages.
        return;
    }
  });

  send('ready', { formats: info.formats, name: info.name, version: info.version });

  return {
    dirty(dirty: boolean) {
      if (!id || dirty === lastDirty) return;
      lastDirty = dirty;
      send('dirty', { id, dirty });
    },
    saveRequest() {
      if (id) send('save-request', { id });
    },
    current: () => id,
    tunnel: () => (on) => {
      const doc = id;
      if (!doc) {
        queueMicrotask(() => on.close());
        return { send() {}, close() {} };
      }
      const mine = { doc, on };
      link = mine;
      send('sync-connect', { id: doc });
      const live = () => link === mine && id === doc;
      return {
        send(text: string) {
          if (live() && text.length <= MAX_SYNC_CHARS) send('sync-send', { id: doc, text });
        },
        close() {
          if (!live()) return;
          link = null;
          send('sync-disconnect', { id: doc });
        },
      };
    },
  };
}

/** Whether this page was loaded to be embedded (`?embed=1`). */
export function embedded(search: string): boolean {
  return new URLSearchParams(search).get('embed') === '1';
}
