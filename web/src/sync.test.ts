// sync.ts against a fake transport and an in-memory server that orders
// batches the way a host's session must (rebase over others since base,
// apply, append, broadcast; docs/collaboration.md).
// Messages are delivered one at a time in an order the test picks, so
// interleavings are explicit and reproducible.

import { readFileSync } from 'node:fs';
import { describe, expect, it, vi } from 'vitest';
import { Engine } from './engine';
import type { Op } from './ops';
import { stateHash, type Batch, type ClientMessage, type Ordered, type ServerMessage } from './protocol';
import { Sync, type Connect } from './sync';

const mod = new WebAssembly.Module(readFileSync(new URL('../public/xlsx_base_engine.wasm', import.meta.url)));
const engine = () => Engine.fromModule(mod);

type Pipe = { id: number; up: string[]; down: string[]; on: { open(): void; message(t: string): void; close(): void }; client: string | null; open: boolean };

/** The protocol's server side, in memory. */
class FakeServer {
  book = engine();
  seq = 0;
  log: Ordered[] = [];
  done = new Map<string, number>();
  pipes: Pipe[] = [];
  private nextPipe = 0;
  /** When set, every message moved is recorded here (for debugging a failing run). */
  trace: string[] | null = null;
  /** Reject the next batch whatever it is (to test rejection). */
  rejectNext = false;

  connect: Connect = (on) => {
    const pipe: Pipe = { id: this.nextPipe++, up: [], down: [], on, client: null, open: true };
    this.pipes.push(pipe);
    queueMicrotask(() => on.open());
    return {
      send: (t) => pipe.open && pipe.up.push(t),
      close: () => this.drop(pipe),
    };
  };

  drop(pipe: Pipe) {
    if (!pipe.open) return;
    pipe.open = false;
    pipe.up = [];
    pipe.down = [];
    pipe.on.close();
  }

  /** Handle every queued client message, then deliver every reply. */
  flush() {
    for (let guard = 0; guard < 10_000; guard++) {
      const p = this.pipes.find((p) => p.open && (p.up.length || p.down.length));
      if (!p) return;
      if (p.up.length) this.up(p);
      else this.down(p);
    }
    throw new Error('flush did not settle');
  }

  /** Move one message, chosen by `r`: a step of a random interleaving. */
  step(r: () => number): boolean {
    const moves = this.pipes.filter((p) => p.open).flatMap((p) => [...(p.up.length ? [() => this.up(p)] : []), ...(p.down.length ? [() => this.down(p)] : [])]);
    if (!moves.length) return false;

    moves[Math.floor(r() * moves.length)]();
    return true;
  }

  private up(p: Pipe) {
    const t = p.up.shift()!;
    this.trace?.push(`c${p.id} -> ${t}`);
    this.receive(p, JSON.parse(t));
  }

  private down(p: Pipe) {
    const t = p.down.shift()!;
    if (!t.startsWith('{"presence"')) this.trace?.push(`c${p.id} <- ${t}`);
    p.on.message(t);
  }

  /** The drift check the real server sends when edits go quiet. */
  check() {
    const hash = stateHash(this.book.snapshotOps());
    for (const q of this.pipes) if (q.client) this.send(q, { check: { seq: this.seq, hash } });
  }

  private send(p: Pipe, m: ServerMessage) {
    if (p.open) p.down.push(JSON.stringify(m));
  }

  private receive(p: Pipe, m: ClientMessage) {
    if ('hello' in m) {
      p.client = m.hello.client;
      const last = m.hello.last;
      const catchUp = last !== null && last <= this.seq;
      return this.send(p, { welcome: { seq: this.seq, snapshot: catchUp ? null : this.book.snapshotOps(), batches: catchUp ? this.log.filter((o) => o.seq > last) : [], peers: [] } });
    }
    if ('presence' in m) return;
    this.batch(p, m);
  }

  private batch(p: Pipe, b: Batch) {
    if (b.batch <= (this.done.get(b.client) ?? -1)) return this.send(p, { acked: b.batch });
    if (this.rejectNext) {
      this.rejectNext = false;
      return this.send(p, { rejected: b.batch, reason: 'test' });
    }
    const theirs = this.log.filter((o) => o.seq > b.base && o.client !== b.client).flatMap((o) => o.ops);
    let mine = b.ops;
    if (theirs.length) {
      const r = this.book.rebaseOps(b.ops, theirs);
      if (!r.ok) return this.send(p, { rejected: b.batch, reason: r.error });
      mine = r.mine;
    }
    this.done.set(b.client, b.batch);
    if (!mine.length) return this.send(p, { acked: b.batch });
    const r = this.book.applyOpsAsServer(mine);
    if (!r.ok) throw new Error(`server apply failed: ${r.error}`);
    const o: Ordered = { seq: ++this.seq, client: b.client, batch: b.batch, ops: mine };
    this.log.push(o);
    for (const q of this.pipes) if (q.client) this.send(q, o);
    // As a session must: formulas the batch's inserts and deletes rewrote
    // that its sender couldn't settle, from the server, to everyone.
    if (r.followup.length) {
      const f: Ordered = { seq: ++this.seq, client: 'server', batch: this.seq, ops: r.followup };
      this.log.push(f);
      for (const q of this.pipes) if (q.client) this.send(q, f);
    }
  }
}

const cells = (sheet: number, cs: [number, number, string][], infer = false): Op => ({ v: 1, op: 'set_cells', sheet, cells: cs, infer });
const insert = (sheet: number, axis: 'rows' | 'cols', at: number, count: number): Op => ({ v: 1, op: 'insert', sheet, axis, at, count });
const del = (sheet: number, axis: 'rows' | 'cols', at: number, count: number): Op => ({ v: 1, op: 'delete', sheet, axis, at, count });

const applyTo = (e: Engine) => (ops: Op[]) => e.applyOps(ops, false).ok;

/** A local edit as the grid's commit makes it: applied settled, then handed to sync. */
function local(c: { engine: Engine; sync: Sync }, ops: Op[]) {
  const r = c.engine.applyOps(ops, true);
  if (!r.ok) return { ok: false as const, error: r.error };
  return { ok: true as const, changes: r.changes, confirmed: c.sync.sent(r.ops) };
}

async function setup(n: number) {
  const server = new FakeServer();
  const clients: { sync: Sync; engine: Engine }[] = [];
  for (let i = 0; i < n; i++) {
    const e = engine();
    clients.push({ sync: await Sync.open({ engine: e, apply: applyTo(e), connect: server.connect, name: `c${i}` }), engine: e });
  }
  await Promise.resolve();
  server.flush();
  return { server, clients };
}

/** Wire messages a client has queued for the server. */
const sent = (s: FakeServer, i: number) => s.pipes.filter((p) => p.open)[i].up.map((t) => JSON.parse(t));

/** The structure log maps rows and columns; compare by mapping, as the server tests do. */
function comparable(snapshot: Op[]) {
  return snapshot.map((op) => {
    if (op.op !== 'restore_log') return op;
    const log = op.log as [number, string, string, number, number][];
    const maps: Record<string, (number | null)[]> = {};
    for (const key of new Set(log.map(([s, a]) => `${s}:${a}`))) {
      maps[key] = Array.from({ length: 60 }, (_, i) => {
        let at: number | null = i;
        for (const [s, a, kind, e, n] of log) {
          if (at === null || `${s}:${a}` !== key) continue;
          at = kind === 'insert' ? (at >= e ? at + n : at) : at < e ? at : at < e + n ? null : at - n;
        }
        return at;
      });
    }
    return { op: 'restore_log', maps };
  });
}

function expectConverged(server: FakeServer, clients: { engine: Engine; sync: Sync }[]) {
  const want = comparable(server.book.snapshotOps());
  for (const c of clients) {
    expect(c.sync.pending).toBe(0);
    expect(comparable(c.engine.snapshotOps())).toEqual(want);
  }
}

describe('sync: pending and rebase', () => {
  it('applies a local edit at once, sends it settled with its base, and drops it on acknowledgement', async () => {
    const { server, clients } = await setup(1);
    const [a] = clients;
    const r = local(a, [cells(0, [[0, 0, '12%']], true)]);
    expect(r.ok && r.changes.some((c) => c.d === '12%')).toBe(true);
    expect(a.sync.pending).toBe(1);
    const [msg] = sent(server, 0);
    expect(msg).toMatchObject({ client: a.sync.id, batch: 1, base: 0 });
    expect(msg.ops.map((o: Op) => o.op)).toEqual(['set_formats', 'set_cells']);
    server.flush();
    expect(a.sync.pending).toBe(0);
    expect(a.sync.seq).toBe(1);
    expect(r.ok && (await r.confirmed)).toEqual({ ok: true });
  });

  it('keeps one batch in flight and merges what is typed meanwhile', async () => {
    const { server, clients } = await setup(1);
    const [a] = clients;
    local(a, [cells(0, [[0, 0, 'one']])]);
    local(a, [cells(0, [[1, 0, 'two']])]);
    local(a, [cells(0, [[2, 0, 'three']])]);
    expect(sent(server, 0)).toHaveLength(1);
    server.step(() => 0); // the server takes batch 1 …
    server.step(() => 0); // … and a hears its acknowledgement, then sends the rest as one
    const next = sent(server, 0);
    expect(next).toHaveLength(1);
    expect(next[0]).toMatchObject({ batch: 3, base: 1 });
    expect(next[0].ops).toHaveLength(2);
    server.flush();
    expect(a.sync.pending).toBe(0);
    expectConverged(server, clients);
  });

  it("rebases pending over someone else's batch: an insert above moves our edit down", async () => {
    const { server, clients } = await setup(2);
    const [a, b] = clients;
    local(b, [insert(0, 'rows', 0, 2)]);
    local(a, [cells(0, [[3, 0, 'mine'], [4, 0, '=A4']])]);
    // b's insert reaches the server first and is broadcast before a's edit is taken.
    const order = [1, 0];
    server.step(() => (order.length ? order.shift()! : 0) / 2);
    server.flush();
    expect(a.engine.input(0, 5, 0)).toBe('mine');
    expect(a.engine.input(0, 6, 0)).toBe('=A6');
    expectConverged(server, clients);
  });

  it('sheet operations are pending like any edit, and a formula naming the new sheet goes with them', async () => {
    const { server, clients } = await setup(2);
    const [a, b] = clients;
    local(a, [cells(0, [[0, 0, 'first']])]);
    const add = local(a, [{ v: 1, op: 'add_sheet', id: 1, name: 'New' }]);
    local(a, [cells(0, [[1, 0, '=New!A1']])]);
    expect(a.engine.sheets()).toEqual([[0, 'Sheet1'], [1, 'New']]);
    server.flush();
    expect(add.ok && (await add.confirmed)).toEqual({ ok: true });
    expect(b.engine.sheets()).toEqual([[0, 'Sheet1'], [1, 'New']]);
    expect(b.engine.input(0, 1, 0)).toBe('=New!A1');
    expectConverged(server, clients);
  });

  it('two new sheets in one round trip: the second maker resyncs and both converge', async () => {
    const { server, clients } = await setup(2);
    const [a, b] = clients;
    local(a, [{ v: 1, op: 'add_sheet', id: 1, name: 'Sheet2' }]);
    local(b, [{ v: 1, op: 'add_sheet', id: 1, name: 'Sheet2' }]);
    const reasons: string[] = [];
    b.sync.on('rejected', (r) => reasons.push(r));
    server.flush();
    expect(reasons).toHaveLength(1);
    expectConverged(server, clients);
    expect(a.engine.sheets()).toEqual([[0, 'Sheet1'], [1, 'Sheet2'], [2, 'Sheet2 (2)']]);
  });

  it('a rename while a pending formula names the sheet rewrites the pending formula', async () => {
    const { server, clients } = await setup(2);
    const [a, b] = clients;
    local(a, [{ v: 1, op: 'add_sheet', id: 1, name: 'Data' }]);
    server.flush();
    local(b, [cells(0, [[0, 0, '=Data!B2']])]);
    local(a, [{ v: 1, op: 'rename_sheet', id: 1, from: 'Data', name: 'Q1' }]);
    // a's rename lands first; b is told while its formula is pending.
    server.step(() => 0.99);
    server.flush();
    // Q1 is also a cell's name, so the sheet name is quoted, as Excel does.
    expect(b.engine.input(0, 0, 0)).toBe("='Q1'!B2");
    expectConverged(server, clients);
  });

  it('a batch acknowledged with nothing left is dropped without a resync', async () => {
    const { server, clients } = await setup(2);
    const [a, b] = clients;
    local(a, [{ v: 1, op: 'add_sheet', id: 1, name: 'Gone' }]);
    server.flush();
    local(b, [cells(1, [[0, 0, 'x']])]);
    local(a, [{ v: 1, op: 'delete_sheet', id: 1, name: 'Gone' }]);
    let rejected = 0;
    b.sync.on('rejected', () => rejected++);
    server.step(() => 0); // a's delete is taken first
    server.flush();
    expect(rejected).toBe(0);
    expectConverged(server, clients);
  });

  it('a rejected batch: discard local edits, ask for a snapshot, take it', async () => {
    const { server, clients } = await setup(1);
    const [a] = clients;
    local(a, [cells(0, [[0, 0, 'kept']])]);
    server.flush();
    server.rejectNext = true;
    const reasons: string[] = [];
    let resets = 0;
    a.sync.on('rejected', (r) => reasons.push(r));
    a.sync.on('reset', () => resets++);
    const r = local(a, [cells(0, [[1, 0, 'refused']])]);
    server.step(() => 0); // the server rejects
    server.step(() => 0); // a hears it and says hello again, with last: null
    expect(reasons).toEqual(['test']);
    expect(sent(server, 0)[0]).toMatchObject({ hello: { last: null } });
    server.flush();
    expect(resets).toBe(1);
    expect(a.engine.input(0, 1, 0)).toBe('');
    expect(a.engine.input(0, 0, 0)).toBe('kept');
    expect(r.ok && (await r.confirmed)).toMatchObject({ ok: false });
    expectConverged(server, clients);
  });

  it("someone else's ops reach the grid through apply, rebased", async () => {
    const { server, clients } = await setup(2);
    const [a, b] = clients;
    const seen: Op[][] = [];
    // A wrapper standing in for the grid's applyRemote.
    (b.sync as unknown as { apply: (ops: Op[]) => boolean }).apply = (ops) => (seen.push(ops), b.engine.applyOps(ops, false).ok);
    local(b, [cells(0, [[5, 0, 'pending']])]);
    local(a, [insert(0, 'rows', 0, 1)]);
    server.step(() => 0.99); // a's insert is taken first
    server.flush();
    expect(seen.flat().map((o) => o.op)).toContain('insert');
    expect(b.engine.input(0, 6, 0)).toBe('pending');
    expectConverged(server, clients);
  });

  it('reconnects with backoff, catches up from its seq, and resends what was in flight', async () => {
    vi.useFakeTimers();
    try {
      const { server, clients } = await setup(2);
      const [a, b] = clients;
      const states: string[] = [];
      a.sync.on('status', (s) => states.push(s.state));
      local(a, [cells(0, [[0, 0, 'in flight']])]);
      server.drop(server.pipes[0]);
      local(b, [insert(0, 'rows', 0, 1)]);
      server.flush();
      expect(states).toEqual(['offline']);
      await vi.advanceTimersByTimeAsync(1000);
      expect(sent(server, 1)[0]).toMatchObject({ hello: { last: 0 } });
      server.flush();
      expect(states).toEqual(['offline', 'connecting', 'online']);
      expect(a.engine.input(0, 1, 0)).toBe('in flight');
      expectConverged(server, clients);
    } finally {
      vi.useRealTimers();
    }
  });

});

// ---- Random interleavings

function rng(seed: number) {
  return () => {
    seed = (seed * 1103515245 + 12345) & 0x7fffffff;
    return seed / 0x7fffffff;
  };
}

function randomOps(r: () => number): Op[] {
  const n = (k: number) => Math.floor(r() * k);
  const col = () => String.fromCharCode(65 + n(6));
  switch (n(8)) {
    case 0:
      return [insert(0, r() < 0.5 ? 'rows' : 'cols', n(8), 1 + n(2))];
    case 1:
      return [del(0, r() < 0.5 ? 'rows' : 'cols', n(8), 1 + n(2))];
    case 2:
      return [{ v: 1, op: 'set_sizes', sheet: 0, axis: 'cols', sizes: [[n(6), 5 + n(20)]] }];
    case 3: {
      const [a, b] = [col(), col()].sort();
      return [cells(0, [[n(8), n(6), `=SUM(${a}1:${b}${1 + n(8)})`]])];
    }
    case 4:
      return [cells(0, [[n(8), n(6), `=${col()}${1 + n(8)}*2`]])];
    default:
      return [cells(0, [[n(8), n(6), String(n(1000))]])];
  }
}

/** One random run; returns null if it converged, or why not. */
export async function randomRun(seed: number, rounds: number, actions?: (Op[] | null)[], trace?: string[], noCheck = false): Promise<{ error: string; actions: (Op[] | null)[]; snaps?: string[] } | null> {
  const r = rng(seed);
  const { server, clients } = await setup(3);
  if (trace) server.trace = trace;
  const done: (Op[] | null)[] = [];
  let k = 0;
  for (let round = 0; round < rounds; round++) {
    for (const c of clients) {
      // Always draw, so a replay with some actions removed keeps the same interleaving.
      const drawn = randomOps(r);
      const ops = actions ? actions[k++] : drawn;
      done.push(ops ?? null);
      if (ops) {
        trace?.push(`c${clients.indexOf(c)} local ${JSON.stringify(ops)}`);
        local(c, ops);
      }
    }
    for (let i = Math.floor(r() * 6); i > 0; i--) server.step(r);
  }
  server.flush();
  // Edits have gone quiet: the server's drift check would heal any copy that
  // diverged (none should; `noCheck` runs without it).
  if (!noCheck) {
    server.check();
    server.flush();
  }
  try {
    expectConverged(server, clients);
    return null;
  } catch (e) {
    const cellsOf = (e: Engine) => JSON.stringify(e.snapshotOps().filter((o) => o.op === 'set_cells'));
    return { error: String(e).slice(0, 2000), actions: done, snaps: [cellsOf(server.book), ...clients.map((c) => cellsOf(c.engine))] };
  }
}

describe('sync: random interleavings converge', () => {
  for (let seed = 1; seed <= 150; seed++) {
    it(`seed ${seed}`, async () => {
      const failed = await randomRun(seed, 12);
      expect(failed?.error ?? null).toBeNull();
    });
  }

  // The copies converge on their own: the drift check is a backstop, not a fix.
  // (Seed 93 once diverged here: three-way insert/delete/formula, now handled
  // in `transform`; see engine/tests/ops.rs.)
  it('without the drift check, every seed converges', async () => {
    for (let seed = 1; seed <= 150; seed++) {
      const failed = await randomRun(seed, 12, undefined, undefined, true);
      expect(failed?.error ?? null, `seed ${seed}`).toBeNull();
    }
  });
});

describe('sync: drift check', () => {
  it('a copy whose hash differs from the server\'s resyncs; an equal one does nothing', async () => {
    const { server, clients } = await setup(2);
    const [a, b] = clients;
    local(a, [cells(0, [[0, 0, 'same']])]);
    server.flush();
    let resets = 0;
    a.sync.on('reset', () => resets++);
    server.check();
    server.flush();
    expect(resets).toBe(0);
    // Drift: change a's copy behind sync's back.
    a.engine.applyOps([cells(0, [[3, 3, 'drift']])], false);
    server.check();
    server.flush();
    expect(resets).toBe(1);
    expect(a.engine.input(0, 3, 3)).toBe('');
    expectConverged(server, clients);
    expect(b.sync.pending).toBe(0);
  });
});
