import { afterEach, describe, expect, it } from 'vitest';
import type { FileSystemFileHandleLike } from '@/utils/fileSystemAccess';
import {
  clearRecentFiles,
  listRecentFiles,
  openRecentFileHandle,
  recordRecentFile,
  removeRecentFile,
  sortRecentFilesNewestFirst,
  type RecentFileRecord,
} from '@/utils/recentFilesStorage';
import {
  listOpenedStencils,
  recordOpenedStencil,
  removeOpenedStencilByFileName,
  reopenRememberedStencilHandle,
} from '@/utils/recentStencilsStorage';

function createMockHandle(options: {
  name: string;
  content?: Uint8Array;
  permission?: 'granted' | 'denied' | 'prompt';
  requestResult?: 'granted' | 'denied';
  throwOnGetFile?: Error;
  sameAs?: Set<string>;
}): FileSystemFileHandleLike {
  const bytes = options.content ?? new Uint8Array([1, 2, 3, 4]);
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return {
    kind: 'file',
    name: options.name,
    async getFile() {
      if (options.throwOnGetFile) {
        throw options.throwOnGetFile;
      }
      return {
        name: options.name,
        size: copy.byteLength,
        async arrayBuffer() {
          return copy.buffer.slice(0);
        },
      } as unknown as File;
    },
    async createWritable() {
      throw new Error('Not needed in test');
    },
    async queryPermission() {
      return options.permission ?? 'granted';
    },
    async requestPermission() {
      return options.requestResult ?? 'granted';
    },
    async isSameEntry(other) {
      if (options.sameAs) {
        return options.sameAs.has(other.name);
      }
      return other.name === options.name;
    },
  };
}

function installMockIndexedDb() {
  const records = new Map<string, RecentFileRecord>();
  const originalIndexedDb = globalThis.indexedDB;

  const makeReq = <T,>(run: () => T): IDBRequest<T> => {
    const req: {
      result?: T;
      error?: Error;
      onsuccess: null | ((ev: Event) => void);
      onerror: null | ((ev: Event) => void);
    } = {
      onsuccess: null,
      onerror: null,
    };
    queueMicrotask(() => {
      try {
        req.result = run();
        req.onsuccess?.(new Event('success'));
      } catch (err) {
        req.error = err instanceof Error ? err : new Error(String(err));
        req.onerror?.(new Event('error'));
      }
    });
    return req as unknown as IDBRequest<T>;
  };

  const mockIndexedDb = {
    open() {
      const openReq: {
        result?: IDBDatabase;
        error?: Error;
        onupgradeneeded: null | ((ev: IDBVersionChangeEvent) => void);
        onsuccess: null | ((ev: Event) => void);
        onerror: null | ((ev: Event) => void);
      } = {
        onupgradeneeded: null,
        onsuccess: null,
        onerror: null,
      };

      const fakeDb = {
        objectStoreNames: { contains: () => true },
        createObjectStore: () => ({}),
        close: () => {},
        transaction() {
          const tx: {
            oncomplete: null | (() => void);
            onabort: null | (() => void);
            onerror: null | (() => void);
            objectStore: () => unknown;
          } = {
            oncomplete: null,
            onabort: null,
            onerror: null,
            objectStore() {
              return {
                getAll: () => makeReq(() => Array.from(records.values())),
                put: (rec: RecentFileRecord) =>
                  makeReq(() => {
                    records.set(rec.id, rec);
                    return rec.id;
                  }),
                delete: (id: string) =>
                  makeReq(() => {
                    records.delete(id);
                    return undefined;
                  }),
                clear: () =>
                  makeReq(() => {
                    records.clear();
                    return undefined;
                  }),
              };
            },
          };
          setTimeout(() => tx.oncomplete?.(), 0);
          return tx as unknown as IDBTransaction;
        },
      } as unknown as IDBDatabase;

      queueMicrotask(() => {
        openReq.result = fakeDb;
        openReq.onsuccess?.(new Event('success'));
      });
      return openReq as unknown as IDBOpenDBRequest;
    },
  } as unknown as IDBFactory;

  Object.defineProperty(globalThis, 'indexedDB', {
    configurable: true,
    value: mockIndexedDb,
  });

  return () => {
    Object.defineProperty(globalThis, 'indexedDB', {
      configurable: true,
      value: originalIndexedDb,
    });
  };
}

let restoreIndexedDb: (() => void) | null = null;

afterEach(() => {
  restoreIndexedDb?.();
  restoreIndexedDb = null;
});

describe('Recent Files storage and handle reopening', () => {
  it('sorts recent files newest first', () => {
    const sorted = sortRecentFilesNewestFirst([
      { id: '1', fileName: 'older.vsdx', lastOpenedAt: '2026-01-01T10:00:00.000Z' },
      { id: '2', fileName: 'newest.vsdx', lastOpenedAt: '2026-02-01T10:00:00.000Z' },
      { id: '3', fileName: 'middle.vsdx', lastOpenedAt: '2026-01-15T10:00:00.000Z' },
    ]);
    expect(sorted.map((r) => r.fileName)).toEqual(['newest.vsdx', 'middle.vsdx', 'older.vsdx']);
  });

  it('reopens a recent file from its saved handle and requests permission when prompted', async () => {
    const handle = createMockHandle({
      name: 'Rack01.vsdx',
      content: new Uint8Array([10, 20, 30]),
      permission: 'prompt',
      requestResult: 'granted',
    });

    const res = await openRecentFileHandle({
      id: 'rack-1',
      fileName: 'Rack01.vsdx',
      lastOpenedAt: new Date().toISOString(),
      handle,
    });

    expect(res.ok).toBe(true);
    if (res.ok) {
      expect(res.file.name).toBe('Rack01.vsdx');
      expect(Array.from(res.bytes)).toEqual([10, 20, 30]);
    }
  });

  it('returns an error when permission is denied or the file is missing on disk', async () => {
    const deniedHandle = createMockHandle({
      name: 'Denied.vsdx',
      permission: 'prompt',
      requestResult: 'denied',
    });
    const deniedRes = await openRecentFileHandle({
      id: 'denied-1',
      fileName: 'Denied.vsdx',
      lastOpenedAt: new Date().toISOString(),
      handle: deniedHandle,
    });
    expect(deniedRes.ok).toBe(false);
    if (!deniedRes.ok) {
      expect(deniedRes.reason).toContain('denied');
    }

    const missingHandle = createMockHandle({
      name: 'Moved.vsdx',
      throwOnGetFile: new Error('A requested file or directory could not be found'),
    });
    const missingRes = await openRecentFileHandle({
      id: 'missing-1',
      fileName: 'Moved.vsdx',
      lastOpenedAt: new Date().toISOString(),
      handle: missingHandle,
    });
    expect(missingRes.ok).toBe(false);
    if (!missingRes.ok) {
      expect(missingRes.reason).toContain('could not be found');
    }
  });

  it('records, deduplicates, lists, removes, and clears recent files in IndexedDB', async () => {
    restoreIndexedDb = installMockIndexedDb();

    const handleA = createMockHandle({ name: 'SiteA.vsdx' });
    const handleB = createMockHandle({ name: 'SiteB.vsdx' });

    const recA1 = await recordRecentFile({
      fileName: 'SiteA.vsdx',
      sizeBytes: 2048,
      handle: handleA,
      lastOpenedAt: '2026-03-01T10:00:00.000Z',
    });
    await recordRecentFile({
      fileName: 'SiteB.vsdx',
      sizeBytes: 4096,
      handle: handleB,
      lastOpenedAt: '2026-03-01T11:00:00.000Z',
    });
    const recA2 = await recordRecentFile({
      fileName: 'SiteA.vsdx',
      sizeBytes: 3072,
      handle: handleA,
      lastOpenedAt: '2026-03-01T12:00:00.000Z',
    });

    expect(recA1?.id).toBe(recA2?.id);

    const list1 = await listRecentFiles();
    expect(list1.map((r) => r.fileName)).toEqual(['SiteA.vsdx', 'SiteB.vsdx']);
    expect(list1[0]?.sizeBytes).toBe(3072);

    await removeRecentFile(list1[0]!.id);
    const list2 = await listRecentFiles();
    expect(list2.map((r) => r.fileName)).toEqual(['SiteB.vsdx']);

    await clearRecentFiles();
    const list3 = await listRecentFiles();
    expect(list3).toEqual([]);
  });

  it('records, lists, reopens, and un-remembers opened stencils by fileName', async () => {
    restoreIndexedDb = installMockIndexedDb();

    const stencilHandle = createMockHandle({
      name: 'TDP - Rack Items.vssx',
      content: new Uint8Array([5, 6, 7]),
    });

    await recordOpenedStencil({
      fileName: 'TDP - Rack Items.vssx',
      title: 'TDP - Rack Items',
      handle: stencilHandle,
    });

    const saved = await listOpenedStencils();
    expect(saved).toHaveLength(1);
    expect(saved[0]?.fileName).toBe('TDP - Rack Items.vssx');

    const reopened = await reopenRememberedStencilHandle(saved[0]!);
    expect(reopened.ok).toBe(true);
    if (reopened.ok) {
      expect(Array.from(reopened.bytes)).toEqual([5, 6, 7]);
    }

    await removeOpenedStencilByFileName('TDP - Rack Items.vssx');
    expect(await listOpenedStencils()).toEqual([]);
  });
});
