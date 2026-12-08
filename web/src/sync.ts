// Multiplayer sync: keeps this copy of the workbook in step with the
// document's session, which the host runs (docs/collaboration.md, section 9).
// docs/collaboration.md sections 3 and 7 are the protocol; web/src/protocol.ts
// has the messages. The transport is the host's: embedded, it's the embed
// tunnel (embed.ts `tunnel()`).
//
// ---- The interface the grid uses -------------------------------------------
//
//   const sync = await Sync.open({
//     engine,                                  // for rebaseOps and snapshotOps only
//     apply: (ops) => applyRemote(ops),        // plays ops the server ordered; false = didn't apply
//     connect: embed.tunnel(),                 // any Connect: the host's transport
//     name: 'Sam',                             // shown to others
//   });
//   onLocalOps((ops) => sync.sent(ops));
//
//   sync.sent(ops)         A local edit the grid has already applied (settled,
//                          as `commit` hands them over). Sync never applies
//                          local edits itself; it sends them and keeps them
//                          as pending. Returns a promise that resolves when
//                          the server confirms it, or { ok: false, reason }
//                          if it was discarded by a resync.
//   apply(ops)             Called with operations to play on the workbook:
//                          someone else's (rebased over our pending edits),
//                          and on a resync a snapshot (it starts with
//                          restore_sheets, which replaces the workbook).
//                          Returning false makes sync resync.
//   sync.select(sel)       Tell others which cell is selected (or null).
//   sync.rename(name)      Change the name others see.
//   sync.on(event, fn)     Returns an unsubscribe function. Events:
//     "reset"    ()         The workbook was replaced by a snapshot (already
//                           passed to apply): clear undo, redraw everything.
//     "presence" (peers)    Everyone else here, with their selected cells.
//     "status"   (status)   { state: "connecting" | "online" | "offline", retryIn? }.
//     "rejected" (reason)   The server refused a batch, or the copies drifted;
//                           local edits not yet confirmed were discarded and
//                           a fresh copy is on its way (a "reset" follows).
//     "gone"     (reason)   The host ended the document; sync has closed
//                           itself, and this copy is all that's left.
//   sync.pending           How many local batches await the server.
//   sync.seq               The last server seq applied.
//   sync.close()
//
// ---- How it works ------------------------------------------------------------
//
// The workbook is always "confirmed (everything up to seq) + pending". On
// someone else's batch, pending is rebased over it and the rebased version
// of theirs is applied (section 3, step 2).
//
// One wire batch is in flight at a time (pending batches typed meanwhile are
// merged into the next). That's stricter than the doc's "send at once", for
// exactness: the server rebases a batch over others' batches since its base
// and skips the sender's own, which is only right if the sender had none
// unconfirmed when it made the batch. With one in flight, `base` is the seq
// after the previous acknowledgement, so the server's rebase is exactly the
// pairwise transform the engine's convergence tests check. Typing fast costs
// nothing: everything typed during a round trip goes in the next wire batch.
//
// Sheet operations: the design says they wait for the server, but the grid
// applies every edit at once, so here they're pending like any other. When
// two clash (two new sheets wanting one id, two renames to one name), the
// other person's no longer applies on top of ours; apply fails and we
// resync from a snapshot, losing our unconfirmed edits. That's rare (two
// people adding a sheet within one round trip), and the follow-up is
// `add_sheet_with_id` from per-client id ranges (section 9).
//
// Nothing is persisted here: the host keeps the document, and a copy that
// reconnects after its page reloads starts from the session's snapshot.

import type { Engine } from './engine';
import type { Op } from './ops';
import { stateHash, type Batch, type Ordered, type Peer, type Selection, type ServerMessage, type Welcome } from './protocol';

/** What sync reads from the engine; it changes the workbook only through `apply`. */
export type SyncEngine = Pick<Engine, 'rebaseOps' | 'snapshotOps'>;
/** Play ordered operations on the workbook (the grid's applyRemote). False if they didn't apply. */
export type Apply = (ops: Op[]) => boolean;

/** One connection: the transport calls `open`, `message` and `close`. */
export type Conn = { send(text: string): void; close(): void };
export type Connect = (on: { open(): void; message(text: string): void; close(): void }) => Conn;

export type Pending = { batch: number; ops: Op[] };

export type Status = { state: 'connecting' | 'online' | 'offline'; retryIn?: number };
export type Confirmed = { ok: true } | { ok: false; reason: string };
type Events = {
  reset: () => void;
  presence: (peers: Peer[]) => void;
  status: (s: Status) => void;
  rejected: (reason: string) => void;
  /** The host ended the document; sync has stopped. This copy is all that's left. */
  gone: (reason: string) => void;
};

export class Sync {
  private conn: Conn | null = null;
  private online = false;
  private closed = false;
  private attempt = 0;
  private timer: ReturnType<typeof setTimeout> | null = null;
  /** The last batch number of the wire batch in flight. */
  private inflight: number | null = null;
  /** Ask for a snapshot on the next hello. */
  private stale = false;
  private sel: Selection | null = null;
  private peers = new Map<string, Peer>();
  private waiting = new Map<number, (c: Confirmed) => void>();
  private listeners = new Map<keyof Events, Set<(...a: never[]) => void>>();
  private pendingList: Pending[] = [];
  private client: string;
  private nextBatch = 1;
  seq = 0;

  private constructor(
    private engine: SyncEngine,
    private apply: Apply,
    private connectFn: Connect,
    private name: string,
  ) {
    this.client = newId();
  }

  /** Connect. The workbook is replaced by the session's copy when the first answer arrives. */
  static async open(o: { engine: SyncEngine; apply: Apply; connect: Connect; name?: string }): Promise<Sync> {
    const s = new Sync(o.engine, o.apply, o.connect, o.name ?? '');
    s.stale = true;
    s.connect();
    return s;
  }

  get pending() {
    return this.pendingList.length;
  }

  /** The client id this tab is known by (others see it in presence). */
  get id() {
    return this.client;
  }

  on<K extends keyof Events>(event: K, fn: Events[K]): () => void {
    let set = this.listeners.get(event);
    if (!set) this.listeners.set(event, (set = new Set()));
    set.add(fn);
    return () => void set.delete(fn);
  }

  /** A local edit, already applied: see the interface above. */
  sent(ops: Op[]): Promise<Confirmed> {
    if (this.closed || !ops.length) return Promise.resolve(this.closed ? { ok: false, reason: 'Closed' } : { ok: true });
    const entry: Pending = { batch: this.nextBatch++, ops };
    this.pendingList.push(entry);
    const confirmed = new Promise<Confirmed>((resolve) => this.waiting.set(entry.batch, resolve));
    this.pump();
    return confirmed;
  }

  select(sel: Selection | null) {
    this.sel = sel;
    if (this.online) this.send({ presence: sel });
  }

  /** Change the name others see next to this person's cell. */
  rename(name: string) {
    this.name = name;
    if (this.online) this.send({ presence: this.sel, name });
  }

  close() {
    this.closed = true;
    if (this.timer !== null) clearTimeout(this.timer);
    this.conn?.close();
    this.conn = null;
    this.online = false;
  }

  // ---- Connection

  private connect() {
    if (this.closed) return;
    this.emit('status', { state: 'connecting' });
    let opened = false;
    const conn = this.connectFn({
      open: () => {
        opened = true;
        this.conn = conn;
        conn.send(JSON.stringify({ hello: { client: this.client, last: this.stale ? null : this.seq, name: this.name } }));
      },
      message: (text) => {
        if (this.conn !== conn) return;
        let msg: ServerMessage;
        try {
          msg = JSON.parse(text);
        } catch {
          return;
        }
        this.receive(msg);
      },
      close: () => {
        if (this.conn !== null && this.conn !== conn) return;
        this.conn = null;
        this.online = false;
        this.inflight = null;
        if (this.closed) return;
        if (opened) this.attempt = 0;
        // Exponential backoff with jitter, so a restarted server isn't stampeded.
        const delay = Math.min(30_000, 500 * 2 ** this.attempt++) * (0.5 + Math.random() / 2);
        this.emit('status', { state: 'offline', retryIn: delay });
        this.timer = setTimeout(() => this.connect(), delay);
      },
    });
  }

  private send(msg: Batch | { presence: Selection | null; name?: string } | { hello: unknown }) {
    this.conn?.send(JSON.stringify(msg));
  }

  /** Send the next wire batch, if nothing is in flight. */
  private pump() {
    if (!this.online || this.stale || this.inflight !== null || this.pendingList.length === 0) return;
    const take = this.pendingList.slice();
    const batch = take[take.length - 1].batch;
    this.inflight = batch;
    this.send({ client: this.client, batch, base: this.seq, ops: take.flatMap((p) => p.ops) });
  }

  // ---- Server messages

  private receive(msg: ServerMessage) {
    if ('welcome' in msg) return this.welcome(msg.welcome);
    if ('presence' in msg) {
      this.peers.set(msg.presence.client, msg.presence);
      return this.emit('presence', [...this.peers.values()]);
    }
    if ('left' in msg) {
      this.peers.delete(msg.left);
      return this.emit('presence', [...this.peers.values()]);
    }
    if ('error' in msg) return console.warn('sync:', msg.error);
    if ('gone' in msg) {
      this.close();
      return this.emit('gone', msg.gone);
    }
    if ('check' in msg) {
      // Only meaningful when this copy is exactly the server's at that seq.
      if (msg.check.seq === this.seq && this.pendingList.length === 0 && !this.stale && stateHash(this.engine.snapshotOps()) !== msg.check.hash) {
        this.resync("This copy drifted from the server's");
      }
      return;
    }
    this.handle(msg);
  }

  private welcome(w: Welcome['welcome']) {
    this.stale = false;
    if (w.snapshot) {
      if (!this.apply(w.snapshot)) throw new Error("The server's snapshot doesn't apply");
      this.seq = w.seq;
      this.dropPending('The workbook was reloaded from the server before this was confirmed');
      this.emit('reset');
    } else {
      for (const o of w.batches) {
        this.handle(o);
        if (this.stale) return; // resyncing; the snapshot replaces the rest
      }
    }
    this.peers = new Map(w.peers.map((p) => [p.client, p]));
    this.emit('presence', [...this.peers.values()]);
    this.online = true;
    this.attempt = 0;
    this.inflight = null;
    this.emit('status', { state: 'online' });
    if (this.sel) this.send({ presence: this.sel });
    this.pump();
  }

  /** Ordered, acknowledged and rejected batches. */
  private handle(msg: ServerMessage) {
    if (!('seq' in msg) && !('acked' in msg) && !('rejected' in msg)) return;
    // Resyncing: whatever arrives before the snapshot is in it.
    if (this.stale) return;
    if ('seq' in msg) this.ordered(msg);
    else if ('acked' in msg) this.acked(msg.acked);
    else this.rejected(msg.rejected, msg.reason);
  }

  private ordered(o: Ordered) {
    if (o.seq <= this.seq) return; // seen already
    if (o.client === this.client) {
      // Our own, acknowledged: it's already applied here (section 3, step 3).
      for (const p of this.takeUpTo(o.batch)) this.settle(p.batch, { ok: true });
      if (this.inflight !== null && o.batch >= this.inflight) this.inflight = null;
    } else if (!this.overPending(o.ops)) {
      return;
    }
    this.seq = o.seq;
    this.pump();
  }

  private acked(batch: number) {
    // Nothing left to do after rebasing, or a resend of one the server had.
    for (const p of this.takeUpTo(batch)) this.settle(p.batch, { ok: true });
    if (this.inflight !== null && batch >= this.inflight) this.inflight = null;
    this.pump();
  }

  private rejected(_batch: number, reason: string) {
    this.resync(reason);
  }

  /**
   * Someone else's ops: rebase pending over them and apply what comes out.
   * False if that failed (resyncing).
   */
  private overPending(theirs: Op[]): boolean {
    let t = theirs;
    for (const p of this.pendingList) {
      if (t.length === 0) break;
      const r = this.engine.rebaseOps(p.ops, t);
      if (!r.ok) {
        this.resync(r.error);
        return false;
      }
      p.ops = r.mine;
      t = r.theirs;
    }
    if (t.length && !this.apply(t)) {
      this.resync("Someone else's edit didn't apply here");
      return false;
    }
    return true;
  }

  private takeUpTo(batch: number): Pending[] {
    const n = this.pendingList.findIndex((p) => p.batch > batch);
    return this.pendingList.splice(0, n === -1 ? this.pendingList.length : n);
  }

  private settle(batch: number, c: Confirmed) {
    this.waiting.get(batch)?.(c);
    this.waiting.delete(batch);
  }

  /** Discard local state and ask for a snapshot (section 3, step 4). */
  private resync(reason: string) {
    this.stale = true;
    this.inflight = null;
    this.emit('rejected', reason);
    if (this.online) this.send({ hello: { client: this.client, last: null, name: this.name } });
  }

  private dropPending(reason: string) {
    for (const p of this.pendingList) this.settle(p.batch, { ok: false, reason });
    this.pendingList = [];
  }

  private emit<K extends keyof Events>(event: K, ...args: Parameters<Events[K]>) {
    for (const fn of this.listeners.get(event) ?? []) (fn as (...a: Parameters<Events[K]>) => void)(...args);
  }
}

function newId(): string {
  const b = crypto.getRandomValues(new Uint8Array(12));
  return btoa(String.fromCharCode(...b)).replace(/\+/g, '-').replace(/\//g, '_');
}
