/**
 * IndexedDB storage for OpenVisio Pro Recent Files with persisted FileSystemFileHandle references.
 *
 * Safe to import in Node/Vitest environments where `indexedDB` is undefined.
 */

import type { FileSystemFileHandleLike } from '@/utils/fileSystemAccess';

const DB_NAME = 'openvisio-recent-files-db';
const DB_VERSION = 1;
const STORE_NAME = 'recent_files';
const MAX_RECENT_FILES = 12;

export const RECENT_FILES_UPDATED_EVENT = 'openvisio:recent-files-updated';

export interface RecentFileRecord {
  id: string;
  fileName: string;
  lastOpenedAt: string; // ISO string
  sizeBytes?: number;
  handle?: FileSystemFileHandleLike;
}

export type OpenRecentFileResult =
  | {
      ok: true;
      file: File;
      bytes: Uint8Array;
      handle: FileSystemFileHandleLike;
    }
  | {
      ok: false;
      reason: string;
    };

function hasIndexedDb(): boolean {
  return typeof indexedDB !== 'undefined' && indexedDB !== null;
}

function dispatchUpdatedEvent(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(RECENT_FILES_UPDATED_EVENT));
  }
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
    request.onerror = () => reject(request.error ?? new Error('Failed to open Recent Files database.'));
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

export function sortRecentFilesNewestFirst(records: RecentFileRecord[]): RecentFileRecord[] {
  return [...records].sort((a, b) => {
    const tA = Date.parse(a.lastOpenedAt);
    const tB = Date.parse(b.lastOpenedAt);
    if (Number.isNaN(tA) && Number.isNaN(tB)) return 0;
    if (Number.isNaN(tA)) return 1;
    if (Number.isNaN(tB)) return -1;
    return tB - tA;
  });
}

function makeFallbackKey(fileName: string): string {
  return fileName.trim().toLowerCase() || 'drawing1.vsdx';
}

function makeUniqueRecentId(fileName: string): string {
  const base = makeFallbackKey(fileName);
  const rand = Math.random().toString(36).slice(2, 8);
  return `${base}::${Date.now()}-${rand}`;
}

export async function recordRecentFile(input: {
  fileName: string;
  sizeBytes?: number;
  handle: FileSystemFileHandleLike;
  lastOpenedAt?: string;
}): Promise<RecentFileRecord | null> {
  if (!hasIndexedDb()) return null;

  const timestamp = input.lastOpenedAt ?? new Date().toISOString();
  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const readTx = db.transaction(STORE_NAME, 'readonly');
    const existingRecords = (await requestToPromise(
      readTx.objectStore(STORE_NAME).getAll(),
    )) as RecentFileRecord[];
    await transactionDone(readTx);

    let matchedId: string | null = null;
    for (const existing of existingRecords) {
      if (existing.handle && typeof existing.handle.isSameEntry === 'function') {
        try {
          if (await existing.handle.isSameEntry(input.handle)) {
            matchedId = existing.id;
            break;
          }
        } catch {
          // Ignore stale/invalid handle comparisons.
        }
      } else if (!existing.handle && makeFallbackKey(existing.fileName) === makeFallbackKey(input.fileName)) {
        matchedId = existing.id;
        break;
      }
    }

    const id = matchedId ?? makeUniqueRecentId(input.fileName);
    const record: RecentFileRecord = {
      id,
      fileName: input.fileName,
      lastOpenedAt: timestamp,
      sizeBytes: input.sizeBytes,
      handle: input.handle,
    };

    const writeTx = db.transaction(STORE_NAME, 'readwrite');
    const store = writeTx.objectStore(STORE_NAME);
    await requestToPromise(store.put(record));

    const allRaw = (await requestToPromise(store.getAll())) as RecentFileRecord[];
    if (allRaw.length > MAX_RECENT_FILES) {
      const oldestFirst = [...sortRecentFilesNewestFirst(allRaw)].reverse();
      const excess = oldestFirst.length - MAX_RECENT_FILES;
      for (let i = 0; i < excess; i += 1) {
        await requestToPromise(store.delete(oldestFirst[i].id));
      }
    }

    await transactionDone(writeTx);
    dispatchUpdatedEvent();
    return record;
  } catch {
    return null;
  } finally {
    db?.close();
  }
}

export async function listRecentFiles(): Promise<RecentFileRecord[]> {
  if (!hasIndexedDb()) return [];

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readonly');
    const store = tx.objectStore(STORE_NAME);
    const allRaw = (await requestToPromise(store.getAll())) as RecentFileRecord[];
    await transactionDone(tx);
    return sortRecentFilesNewestFirst(allRaw);
  } catch {
    return [];
  } finally {
    db?.close();
  }
}

export async function removeRecentFile(id: string): Promise<void> {
  if (!hasIndexedDb()) return;

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    await requestToPromise(store.delete(id));
    await transactionDone(tx);
    dispatchUpdatedEvent();
  } catch {
    // Ignore storage cleanup errors.
  } finally {
    db?.close();
  }
}

export async function clearRecentFiles(): Promise<void> {
  if (!hasIndexedDb()) return;

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    await requestToPromise(store.clear());
    await transactionDone(tx);
    dispatchUpdatedEvent();
  } catch {
    // Ignore storage cleanup errors.
  } finally {
    db?.close();
  }
}

/**
 * Attempt to re-open a recent file from its saved FileSystemFileHandle.
 * Returns `{ ok: false, reason }` if the file was moved/deleted or permission was denied.
 */
export async function openRecentFileHandle(record: RecentFileRecord): Promise<OpenRecentFileResult> {
  const handle = record.handle;
  if (!handle) {
    return {
      ok: false,
      reason: 'Saved folder reference is no longer available.',
    };
  }

  try {
    if (typeof handle.queryPermission === 'function') {
      const current = await handle.queryPermission({ mode: 'read' });
      if (current !== 'granted') {
        if (typeof handle.requestPermission === 'function') {
          const requested = await handle.requestPermission({ mode: 'read' });
          if (requested !== 'granted') {
            return {
              ok: false,
              reason: 'Folder/file access permission was denied.',
            };
          }
        } else {
          return {
            ok: false,
            reason: 'Folder/file access permission is required.',
          };
        }
      }
    }

    const file = await handle.getFile();
    const buffer = await file.arrayBuffer();
    return {
      ok: true,
      file,
      bytes: new Uint8Array(buffer),
      handle,
    };
  } catch (err) {
    const message = err instanceof Error && err.message ? err.message : 'File could not be read from disk.';
    return {
      ok: false,
      reason: message,
    };
  }
}
