// The .xlsx file a sheet was opened from, kept in this browser's IndexedDB so
// export still preserves everything unedited after a reload. Local only: it
// never leaves the browser, and pages work without it (private windows,
// blocked storage), exporting a new workbook instead.

const DB = 'xlsx-base';
const FILES = 'files';
const KEY = 'source';

export interface SourceFile {
  name: string;
  bytes: Uint8Array;
}

function open(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(FILES);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function run<T>(mode: IDBTransactionMode, f: (s: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const db = await open();
  try {
    return await new Promise<T>((resolve, reject) => {
      const req = f(db.transaction(FILES, mode).objectStore(FILES));
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  } finally {
    db.close();
  }
}

export async function saveSource(file: SourceFile): Promise<void> {
  try {
    await run('readwrite', (s) => s.put(file, KEY));
  } catch {
    // Storage unavailable: export will write a new workbook after a reload.
  }
}

export async function loadSource(): Promise<SourceFile | null> {
  try {
    return ((await run('readonly', (s) => s.get(KEY))) as SourceFile | undefined) ?? null;
  } catch {
    return null;
  }
}

export async function forgetSource(): Promise<void> {
  try {
    await run('readwrite', (s) => s.delete(KEY));
  } catch {
    // Nothing stored, or storage unavailable.
  }
}
