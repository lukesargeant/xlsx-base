import { beforeEach, describe, expect, it } from 'vitest';
import { embedded, MAX_BYTES, startEmbed, type Editor, type Win } from './embed';
import { Sync, type SyncEngine } from './sync';

const HUB = 'http://127.0.0.1:5300';

/** A fake host: the parent window records what the editor posts, and `send` delivers a message as the hub would. */
function fakeHost() {
  const posted: { msg: Record<string, unknown>; origin: string; transfer?: Transferable[] }[] = [];
  let listener: ((e: { origin: string; source: unknown; data: unknown }) => void) | null = null;
  const parent = { postMessage: (msg: unknown, origin: string, transfer?: Transferable[]) => posted.push({ msg: msg as Record<string, unknown>, origin, transfer }) };
  const win: Win = { parent, addEventListener: (_t, l) => (listener = l) };
  const send = (data: Record<string, unknown>, origin = HUB, source: unknown = parent) => listener!({ origin, source, data: { protocol: 'base-embed', v: 1, ...data } });
  const types = () => posted.map((p) => p.msg.type);
  return { win, posted, send, types };
}

function fakeEditor() {
  const calls: string[] = [];
  let doc: Uint8Array | null = null;
  const ed: Editor & { calls: string[] } = {
    calls,
    open(bytes, name, ro) {
      if (bytes && bytes[0] === 0) throw new Error('not an xlsx');
      doc = bytes ?? new Uint8Array([9]);
      calls.push(`open ${name} ${ro}`);
    },
    save() {
      calls.push('save');
      return doc!;
    },
    saved() {
      calls.push('saved');
    },
    close() {
      calls.push('close');
      doc = null;
    },
  };
  return ed;
}

describe('embed protocol (editor side)', () => {
  let host: ReturnType<typeof fakeHost>;
  let ed: ReturnType<typeof fakeEditor>;
  beforeEach(() => {
    host = fakeHost();
    ed = fakeEditor();
  });

  it('announces itself to each allowed origin', () => {
    startEmbed(host.win, [HUB, 'https://hub.example'], ed, { name: 'xlsx-base', version: '0.1.0', formats: ['xlsx'] });
    expect(host.posted.map((p) => p.origin)).toEqual([HUB, 'https://hub.example']);
    expect(host.posted[0].msg).toEqual({ protocol: 'base-embed', v: 1, type: 'ready', formats: ['xlsx'], name: 'xlsx-base', version: '0.1.0' });
  });

  it('opens, reports dirtiness once per change, saves with a transferable and closes', () => {
    const e = startEmbed(host.win, [HUB, 'https://hub.example'], ed, { name: 'xlsx-base', version: '0', formats: ['xlsx'] });
    host.send({ type: 'open', id: 'd1', name: 'a.xlsx', bytes: new Uint8Array([1, 2, 3]).buffer });
    expect(ed.calls).toEqual(['open a.xlsx false']);
    expect(host.posted.at(-1)).toMatchObject({ msg: { type: 'opened', id: 'd1' }, origin: HUB });
    e.dirty(true);
    e.dirty(true);
    expect(host.types().filter((t) => t === 'dirty').length).toBe(1);
    host.send({ type: 'save', id: 'd1', requestId: 'r1' });
    const saved = host.posted.find((p) => p.msg.type === 'saved')!;
    expect(saved.msg).toMatchObject({ id: 'd1', requestId: 'r1' });
    expect(new Uint8Array(saved.msg.bytes as ArrayBuffer)).toEqual(new Uint8Array([1, 2, 3]));
    expect(saved.transfer).toEqual([saved.msg.bytes]);
    expect(host.posted.at(-1)!.msg).toMatchObject({ type: 'dirty', dirty: false });
    e.saveRequest();
    expect(host.posted.at(-1)!.msg).toMatchObject({ type: 'save-request', id: 'd1' });
    host.send({ type: 'close', id: 'd1' });
    expect(host.posted.at(-1)!.msg).toMatchObject({ type: 'closed', id: 'd1' });
    expect(e.current()).toBeNull();
  });

  it('opens a blank document for null bytes, read-only when asked', () => {
    startEmbed(host.win, [HUB], ed, { name: 'xlsx-base', version: '0', formats: ['xlsx'] });
    host.send({ type: 'open', id: 'd2', name: 'New', bytes: null, readOnly: true });
    expect(ed.calls).toEqual(['open New true']);
  });

  it('ignores other origins, other windows, other protocols and other ids', () => {
    startEmbed(host.win, [HUB], ed, { name: 'xlsx-base', version: '0', formats: ['xlsx'] });
    const before = host.posted.length;
    host.send({ type: 'open', id: 'x', name: 'a', bytes: null }, 'https://evil.example');
    host.send({ type: 'open', id: 'x', name: 'a', bytes: null }, HUB, { postMessage() {} });
    host.send({ type: 'open', id: 'x', name: 'a', bytes: null, v: 2 });
    host.send({ type: 'open', id: 'x', name: 'a', bytes: null, protocol: 'other' });
    host.send({ type: 'unknown-type', id: 'x' });
    expect(ed.calls).toEqual([]);
    expect(host.posted.length).toBe(before);
    host.send({ type: 'open', id: 'd1', name: 'a', bytes: null });
    host.send({ type: 'save', id: 'other', requestId: 'r' });
    host.send({ type: 'close', id: 'other' });
    expect(ed.calls).toEqual(['open a false']);
  });

  it('answers with errors and keeps what it had', () => {
    startEmbed(host.win, [HUB], ed, { name: 'xlsx-base', version: '0', formats: ['xlsx'] });
    host.send({ type: 'open', id: 'bad', name: 'a', bytes: new Uint8Array([0]).buffer });
    expect(host.posted.at(-1)!.msg).toMatchObject({ type: 'error', id: 'bad', message: 'not an xlsx' });
    host.send({ type: 'open', id: 'big', name: 'a', bytes: new ArrayBuffer(MAX_BYTES + 1) });
    expect(host.posted.at(-1)!.msg).toMatchObject({ type: 'error', id: 'big' });
    host.send({ type: 'open', id: 'str', name: 'a', bytes: 'not bytes' });
    expect(host.posted.at(-1)!.msg).toMatchObject({ type: 'error', id: 'str' });
    // Nothing opened, so saves are ignored.
    host.send({ type: 'save', id: 'bad', requestId: 'r' });
    expect(ed.calls).toEqual([]);
  });

  it('reads ?embed=1', () => {
    expect(embedded('?embed=1')).toBe(true);
    expect(embedded('?embed=0')).toBe(false);
    expect(embedded('')).toBe(false);
  });
});

describe('sync tunnel (editor side)', () => {
  function opened() {
    const host = fakeHost();
    const shares: boolean[] = [];
    const names: (string | undefined)[] = [];
    const ed: Editor = { ...fakeEditor(), share: (s, n) => void (shares.push(s), names.push(n)) };
    const embed = startEmbed(host.win, [HUB], ed, { name: 'xlsx-base', version: '1', formats: ['xlsx'] });
    host.send({ type: 'open', id: 'doc-1', name: 'a.xlsx', bytes: null });
    return { host, embed, shares, names };
  }
  const events = () => {
    const seen: string[] = [];
    return { seen, on: { open: () => void seen.push('open'), message: (t: string) => void seen.push(`msg ${t}`), close: () => void seen.push('close') } };
  };
  const tunnelMsgs = (h: ReturnType<typeof fakeHost>) => h.posted.map((p) => p.msg).filter((m) => String(m.type).startsWith('sync-'));

  it('hears share for the open document only, with the name when the host gives one', () => {
    const { host, shares, names } = opened();
    host.send({ type: 'share', id: 'doc-2', shared: true });
    host.send({ type: 'share', id: 'doc-1', shared: 'yes' });
    host.send({ type: 'share', id: 'doc-1', shared: true });
    host.send({ type: 'share', id: 'doc-1', shared: true, name: '  Ana Lima  ' });
    host.send({ type: 'share', id: 'doc-1', shared: true, name: 42 });
    host.send({ type: 'share', id: 'doc-1', shared: true, name: 'x'.repeat(200) });
    host.send({ type: 'share', id: 'doc-1', shared: false });
    expect(shares).toEqual([true, true, true, true, false]);
    expect(names).toEqual([undefined, 'Ana Lima', undefined, 'x'.repeat(80), undefined]);
  });

  it('is a sync transport: connect, frames both ways, disconnect', () => {
    const { host, embed } = opened();
    const e = events();
    const conn = embed.tunnel()(e.on);
    host.send({ type: 'sync-open', id: 'doc-1' });
    conn.send('{"hello":{}}');
    host.send({ type: 'sync-message', id: 'doc-1', text: '{"welcome":{}}' });
    conn.close();
    conn.send('after close');
    expect(e.seen).toEqual(['open', 'msg {"welcome":{}}']);
    expect(tunnelMsgs(host).map((m) => [m.type, m.id, m.text])).toEqual([
      ['sync-connect', 'doc-1', undefined],
      ['sync-send', 'doc-1', '{"hello":{}}'],
      ['sync-disconnect', 'doc-1', undefined],
    ]);
    expect(host.posted.filter((p) => String(p.msg.type).startsWith('sync-')).every((p) => p.origin === HUB)).toBe(true);
  });

  it('a host close reaches the connection once; a new connection replaces the old', () => {
    const { host, embed } = opened();
    const a = events();
    const b = events();
    const first = embed.tunnel()(a.on);
    embed.tunnel()(b.on);
    host.send({ type: 'sync-message', id: 'doc-1', text: 'x' });
    first.send('from the replaced one');
    host.send({ type: 'sync-close', id: 'doc-1' });
    host.send({ type: 'sync-close', id: 'doc-1' });
    expect(a.seen).toEqual([]);
    expect(b.seen).toEqual(['msg x', 'close']);
    expect(tunnelMsgs(host).map((m) => m.type)).toEqual(['sync-connect', 'sync-connect']);
  });

  it('ignores tunnel messages from elsewhere or for another document, and oversized frames', () => {
    const { host, embed } = opened();
    const e = events();
    embed.tunnel()(e.on);
    host.send({ type: 'sync-message', id: 'doc-1', text: 'forged' }, 'http://evil.example');
    host.send({ type: 'sync-message', id: 'doc-1', text: 'forged' }, HUB, {});
    host.send({ type: 'sync-message', id: 'doc-2', text: 'other' });
    host.send({ type: 'sync-message', id: 'doc-1', text: 7 });
    host.send({ type: 'sync-message', id: 'doc-1', text: 'x'.repeat(16 * 1024 * 1024 + 1) });
    expect(e.seen).toEqual([]);
  });

  it('opening another document or closing this one silences the old connection', () => {
    const { host, embed } = opened();
    const e = events();
    const conn = embed.tunnel()(e.on);
    host.send({ type: 'open', id: 'doc-2', name: 'b.xlsx', bytes: null });
    host.send({ type: 'sync-message', id: 'doc-1', text: 'late' });
    conn.send('late');
    expect(e.seen).toEqual([]);
    expect(tunnelMsgs(host).map((m) => m.type)).toEqual(['sync-connect']);
  });

  it('with no document open, a connection closes at once', async () => {
    const host = fakeHost();
    const embed = startEmbed(host.win, [HUB], fakeEditor(), { name: 'xlsx-base', version: '1', formats: ['xlsx'] });
    const e = events();
    embed.tunnel()(e.on);
    await Promise.resolve();
    expect(e.seen).toEqual(['close']);
    expect(tunnelMsgs(host)).toEqual([]);
  });

  it('carries the real sync client: hello goes out once the host connects', async () => {
    const { host, embed } = opened();
    const engine = { rebaseOps: (mine: unknown) => mine, snapshotOps: () => [] } as unknown as SyncEngine;
    const sync = await Sync.open({ engine, apply: () => true, connect: embed.tunnel(), name: 'Ana' });
    host.send({ type: 'sync-open', id: 'doc-1' });
    const sent = tunnelMsgs(host).filter((m) => m.type === 'sync-send');
    expect(sent).toHaveLength(1);
    expect(JSON.parse(String(sent[0].text))).toMatchObject({ hello: { client: sync.id, last: null, name: 'Ana' } });
    sync.close();
  });
});
