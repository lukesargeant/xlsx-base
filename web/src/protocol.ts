// The multiplayer wire protocol: JSON text frames over one WebSocket per
// document (docs/collaboration.md, sections 3 and 7). Shared by the client
// (sync.ts) and the host's session, which imports it, so the two can't drift.
//
// Operations are opaque here: the engine on each side validates them.

import type { Op } from './ops';

/** A person's selected cell, shown to others. Not logged. */
export type Selection = { sheet: number; row: number; col: number };
export type Peer = { client: string; name: string; sel: Selection | null };

/** An accepted batch as the server ordered it (also the sender's acknowledgement). */
export type Ordered = { seq: number; client: string; batch: number; ops: Op[] };


// ---- client → server

/**
 * First message on every connection, and the way to ask for a fresh copy.
 * `last` is the last seq the client has applied, or null for "send me
 * everything" (a snapshot).
 */
export type Hello = { hello: { client: string; last: number | null; name: string } };
/** One user action (or several, merged), applied all-or-nothing. */
export type Batch = { client: string; batch: number; base: number; ops: Op[] };
/** The selected cell; `name`, when given, is a new name to show others. */
export type PresenceIn = { presence: Selection | null; name?: string };
export type ClientMessage = Hello | Batch | PresenceIn;

// ---- server → client

/**
 * The answer to hello: either the batches after `last`, or (when those are
 * gone, or `last` was null) a snapshot to replace the workbook with, at
 * `seq`, and no batches. Also sent unasked when the host replaces the file.
 */
export type Welcome = {
  welcome: { seq: number; snapshot: Op[] | null; batches: Ordered[]; peers: Peer[] };
};
/**
 * Sender only: the batch is accepted but had nothing left to do after
 * rebasing (say, its sheet was deleted), or it was a resend of one already
 * in the log. It takes no seq.
 */
export type Acked = { acked: number };
/** Sender only: applying the batch failed, so the copies have drifted; resync. */
export type Rejected = { rejected: number; reason: string };
export type PresenceOut = { presence: Peer };
export type Left = { left: string };
/**
 * The server's workbook hash at `seq` (see `stateHash`), sent when edits go
 * quiet and every so often while they don't. A client at that seq with
 * nothing pending compares its own and resyncs if they differ: the backstop
 * for copies that drift (docs/collaboration.md, section 10).
 */
export type Check = { check: { seq: number; hash: string } };
/** Something malformed; the connection stays open. */
export type ErrorMessage = { error: string };
/** The document no longer exists (deleted after going unused); the client stops connecting. */
export type Gone = { gone: string };
export type ServerMessage = Welcome | Ordered | Acked | Rejected | PresenceOut | Left | Check | ErrorMessage | Gone;

/** Operations only a snapshot may carry: a client sending one would wipe the document. */
export const snapshotOnly = (op: Op) => op.op === 'restore_sheets' || op.op === 'restore_log';

/**
 * A hash of a workbook's snapshot for drift checks. The structure log is
 * left out: copies may list the same moves in a different order (section 6).
 * Not cryptographic (cyrb53, 53 bits); it only has to notice accidents.
 */
export function stateHash(snapshot: Op[]): string {
  const text = JSON.stringify(snapshot.filter((o) => o.op !== 'restore_log'));
  let h1 = 0xdeadbeef;
  let h2 = 0x41c6ce57;
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36);
}
