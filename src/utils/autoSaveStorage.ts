/**
 * IndexedDB storage for OpenVisio Pro AutoSave & Crash Recovery snapshots.
 *
 * Safe to import in Node/Vitest environments where `indexedDB` is undefined.
 */

const DB_NAME = 'openvisio-autosave-db';
const DB_VERSION = 1;
const STORE_NAME = 'snapshots';
const MAX_SNAPSHOTS = 10;

export const AUTOSAVE_UPDATED_EVENT = 'openvisio:autosave-updated';

export interface AutoSaveSnapshotRecord {
  id: string;
  fileName: string;
  title: string;
  savedAt: string; // ISO string
  pageCount: number;
  sizeBytes: number;
  bytes: Uint8Array;
}

interface StoredAutoSaveSnapshotRecord {
  id: string;
  fileName: string;
  title: string;
  savedAt: string;
  pageCount: number;
  sizeBytes: number;
  bytes: ArrayBuffer | Uint8Array;
}

export function getAutoSaveSnapshotKey(fileName: string): string {
  return fileName.trim().toLowerCase() || 'drawing1.vsdx';
}

function hasIndexedDb(): boolean {
  return typeof indexedDB !== 'undefined' && indexedDB !== null;
}

function dispatchUpdatedEvent(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(AUTOSAVE_UPDATED_EVENT));
  }
}

function normalizeBytes(raw: ArrayBuffer | Uint8Array | unknown): Uint8Array {
  if (raw instanceof Uint8Array) {
    return new Uint8Array(raw);
  }
  if (raw instanceof ArrayBuffer) {
    return new Uint8Array(raw.slice(0));
  }
  if (ArrayBuffer.isView(raw)) {
    return new Uint8Array(raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength));
  }
  return new Uint8Array(0);
}

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('Failed to open AutoSave database.'));
  });
}

function requestToPromise<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error('IndexedDB request failed.'));
  });
}

function transactionDone(tx: IDBTransaction): Promise<void> {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onabort = () => reject(tx.error ?? new Error('IndexedDB transaction aborted.'));
    tx.onerror = () => reject(tx.error ?? new Error('IndexedDB transaction failed.'));
  });
}

function toRecord(raw: StoredAutoSaveSnapshotRecord): AutoSaveSnapshotRecord {
  const bytes = normalizeBytes(raw.bytes);
  return {
    id: raw.id,
    fileName: raw.fileName,
    title: raw.title,
    savedAt: raw.savedAt,
    pageCount: raw.pageCount,
    sizeBytes: typeof raw.sizeBytes === 'number' ? raw.sizeBytes : bytes.byteLength,
    bytes,
  };
}

function sortNewestFirst(records: AutoSaveSnapshotRecord[]): AutoSaveSnapshotRecord[] {
  return [...records].sort((a, b) => {
    const tA = Date.parse(a.savedAt);
    const tB = Date.parse(b.savedAt);
    if (Number.isNaN(tA) && Number.isNaN(tB)) return 0;
    if (Number.isNaN(tA)) return 1;
    if (Number.isNaN(tB)) return -1;
    return tB - tA;
  });
}

export async function saveAutoSaveSnapshot(
  input: Omit<AutoSaveSnapshotRecord, 'id' | 'sizeBytes'>,
): Promise<AutoSaveSnapshotRecord | null> {
  if (!hasIndexedDb()) return null;

  const id = getAutoSaveSnapshotKey(input.fileName);
  const copy = new Uint8Array(input.bytes);
  const buffer = copy.buffer.slice(copy.byteOffset, copy.byteOffset + copy.byteLength);
  const record: StoredAutoSaveSnapshotRecord = {
    id,
    fileName: input.fileName,
    title: input.title,
    savedAt: input.savedAt,
    pageCount: input.pageCount,
    sizeBytes: copy.byteLength,
    bytes: buffer,
  };

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    await requestToPromise(store.put(record));

    const allRaw = (await requestToPromise(store.getAll())) as StoredAutoSaveSnapshotRecord[];
    if (allRaw.length > MAX_SNAPSHOTS) {
      const oldestFirst = [...allRaw].sort((a, b) => {
        const tA = Date.parse(a.savedAt);
        const tB = Date.parse(b.savedAt);
        if (Number.isNaN(tA) && Number.isNaN(tB)) return 0;
        if (Number.isNaN(tA)) return -1;
        if (Number.isNaN(tB)) return 1;
        return tA - tB;
      });
      const excess = oldestFirst.length - MAX_SNAPSHOTS;
      for (let i = 0; i < excess; i += 1) {
        await requestToPromise(store.delete(oldestFirst[i].id));
      }
    }

    await transactionDone(tx);
    dispatchUpdatedEvent();
    return {
      id,
      fileName: input.fileName,
      title: input.title,
      savedAt: input.savedAt,
      pageCount: input.pageCount,
      sizeBytes: copy.byteLength,
      bytes: copy,
    };
  } finally {
    db?.close();
  }
}

export async function listAutoSaveSnapshots(): Promise<AutoSaveSnapshotRecord[]> {
  if (!hasIndexedDb()) return [];

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readonly');
    const store = tx.objectStore(STORE_NAME);
    const allRaw = (await requestToPromise(store.getAll())) as StoredAutoSaveSnapshotRecord[];
    await transactionDone(tx);
    return sortNewestFirst(allRaw.map(toRecord));
  } catch {
    return [];
  } finally {
    db?.close();
  }
}

export async function deleteAutoSaveSnapshot(id: string): Promise<void> {
  if (!hasIndexedDb()) return;

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    await requestToPromise(store.delete(id));
    await transactionDone(tx);
    dispatchUpdatedEvent();
  } finally {
    db?.close();
  }
}

export async function clearAllAutoSaveSnapshots(): Promise<void> {
  if (!hasIndexedDb()) return;

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    await requestToPromise(store.clear());
    await transactionDone(tx);
    dispatchUpdatedEvent();
  } finally {
    db?.close();
  }
}
