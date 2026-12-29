/**
 * IndexedDB storage for remembered opened Stencils with persisted FileSystemFileHandle references.
 *
 * Safe to import in Node/Vitest environments where `indexedDB` is undefined.
 */

import type { FileSystemFileHandleLike } from '@/utils/fileSystemAccess';
import { openRecentFileHandle, type OpenRecentFileResult } from '@/utils/recentFilesStorage';

const DB_NAME = 'openvisio-recent-stencils-db';
const DB_VERSION = 1;
const STORE_NAME = 'open_stencils';
const MAX_OPEN_STENCILS = 16;

export interface RememberedStencilRecord {
  id: string;
  fileName: string;
  title: string;
  lastOpenedAt: string; // ISO string
  handle?: FileSystemFileHandleLike;
}

function hasIndexedDb(): boolean {
  return typeof indexedDB !== 'undefined' && indexedDB !== null;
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
    request.onerror = () =>
      reject(request.error ?? new Error('Failed to open Remembered Stencils database.'));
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

function makeFallbackKey(fileName: string): string {
  return fileName.trim().toLowerCase() || 'stencil.vssx';
}

function makeUniqueStencilRecordId(fileName: string): string {
  const base = makeFallbackKey(fileName);
  const rand = Math.random().toString(36).slice(2, 8);
  return `${base}::${Date.now()}-${rand}`;
}

export async function recordOpenedStencil(input: {
  fileName: string;
  title?: string;
  handle: FileSystemFileHandleLike;
  lastOpenedAt?: string;
}): Promise<RememberedStencilRecord | null> {
  if (!hasIndexedDb()) return null;

  const timestamp = input.lastOpenedAt ?? new Date().toISOString();
  const title = input.title?.trim() || input.fileName.replace(/\.[^.]+$/, '');
  let db: IDBDatabase | null = null;

  try {
    db = await openDatabase();
    const readTx = db.transaction(STORE_NAME, 'readonly');
    const existingRecords = (await requestToPromise(
      readTx.objectStore(STORE_NAME).getAll(),
    )) as RememberedStencilRecord[];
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
      } else if (makeFallbackKey(existing.fileName) === makeFallbackKey(input.fileName)) {
        matchedId = existing.id;
        break;
      }
    }

    const id = matchedId ?? makeUniqueStencilRecordId(input.fileName);
    const record: RememberedStencilRecord = {
      id,
      fileName: input.fileName,
      title,
      lastOpenedAt: timestamp,
      handle: input.handle,
    };

    const writeTx = db.transaction(STORE_NAME, 'readwrite');
    const store = writeTx.objectStore(STORE_NAME);
    await requestToPromise(store.put(record));

    const allRaw = (await requestToPromise(store.getAll())) as RememberedStencilRecord[];
    if (allRaw.length > MAX_OPEN_STENCILS) {
      const oldestFirst = [...allRaw].sort((a, b) => Date.parse(a.lastOpenedAt) - Date.parse(b.lastOpenedAt));
      const excess = oldestFirst.length - MAX_OPEN_STENCILS;
      for (let i = 0; i < excess; i += 1) {
        await requestToPromise(store.delete(oldestFirst[i].id));
      }
    }

    await transactionDone(writeTx);
    return record;
  } catch {
    return null;
  } finally {
    db?.close();
  }
}

export async function listOpenedStencils(): Promise<RememberedStencilRecord[]> {
  if (!hasIndexedDb()) return [];

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readonly');
    const allRaw = (await requestToPromise(
      tx.objectStore(STORE_NAME).getAll(),
    )) as RememberedStencilRecord[];
    await transactionDone(tx);
    return [...allRaw].sort((a, b) => Date.parse(a.lastOpenedAt) - Date.parse(b.lastOpenedAt));
  } catch {
    return [];
  } finally {
    db?.close();
  }
}

export async function removeOpenedStencil(id: string): Promise<void> {
  if (!hasIndexedDb()) return;

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    await requestToPromise(tx.objectStore(STORE_NAME).delete(id));
    await transactionDone(tx);
  } catch {
    // Ignore storage cleanup errors.
  } finally {
    db?.close();
  }
}

export async function removeOpenedStencilByFileName(fileName: string): Promise<void> {
  if (!hasIndexedDb()) return;
  const targetKey = makeFallbackKey(fileName);
  const all = await listOpenedStencils();
  for (const entry of all) {
    if (makeFallbackKey(entry.fileName) === targetKey) {
      await removeOpenedStencil(entry.id);
    }
  }
}

export async function clearOpenedStencils(): Promise<number> {
  if (!hasIndexedDb()) return 0;

  let db: IDBDatabase | null = null;
  try {
    db = await openDatabase();
    const tx = db.transaction(STORE_NAME, 'readwrite');
    const store = tx.objectStore(STORE_NAME);
    const existing = (await requestToPromise(store.getAll())) as RememberedStencilRecord[];
    await requestToPromise(store.clear());
    await transactionDone(tx);
    return existing.length;
  } catch {
    return 0;
  } finally {
    db?.close();
  }
}

export async function reopenRememberedStencilHandle(
  record: RememberedStencilRecord,
): Promise<OpenRecentFileResult> {
  return openRecentFileHandle({
    id: record.id,
    fileName: record.fileName,
    lastOpenedAt: record.lastOpenedAt,
    handle: record.handle,
  });
}
