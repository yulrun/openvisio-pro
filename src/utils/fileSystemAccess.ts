/**
 * File System Access API helpers with safe fallback downloads.
 *
 * Safe to import in Node/Vitest environments where `window` and `document` are undefined.
 */

import { recordRecentFile } from '@/utils/recentFilesStorage';

interface FileSystemWritableFileStreamLike {
  write: (data: Blob | BufferSource | string) => Promise<void>;
  close: () => Promise<void>;
}

export interface FileSystemFileHandleLike {
  readonly kind: 'file';
  readonly name: string;
  getFile: () => Promise<File>;
  createWritable: () => Promise<FileSystemWritableFileStreamLike>;
  queryPermission?: (descriptor?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  requestPermission?: (descriptor?: { mode?: 'read' | 'readwrite' }) => Promise<'granted' | 'denied' | 'prompt'>;
  isSameEntry?: (other: FileSystemFileHandleLike) => Promise<boolean>;
}

interface FilePickerAcceptTypeLike {
  description?: string;
  accept: Record<string, string[]>;
}

interface SaveFilePickerOptionsLike {
  suggestedName?: string;
  startIn?: FileSystemFileHandleLike | 'desktop' | 'documents' | 'downloads' | 'music' | 'pictures' | 'videos';
  types?: FilePickerAcceptTypeLike[];
  excludeAcceptAllOption?: boolean;
}

interface OpenFilePickerOptionsLike {
  multiple?: boolean;
  types?: FilePickerAcceptTypeLike[];
  excludeAcceptAllOption?: boolean;
}

interface FileSystemAccessWindow {
  showSaveFilePicker?: (options?: SaveFilePickerOptionsLike) => Promise<FileSystemFileHandleLike>;
  showOpenFilePicker?: (options?: OpenFilePickerOptionsLike) => Promise<FileSystemFileHandleLike[]>;
}

export interface SaveFileResult {
  saved: boolean;
  fileName: string;
  method: 'picker' | 'download' | 'cancelled';
}

export interface OpenFilePickerResult {
  file: File;
  handle: FileSystemFileHandleLike;
}

const VISIO_OPEN_TYPES: FilePickerAcceptTypeLike[] = [
  {
    description: 'Visio Files',
    accept: {
      'application/vnd.ms-visio.drawing': ['.vsdx', '.vsdm'],
      'application/vnd.ms-visio.stencil': ['.vssx', '.vssm'],
      'application/vnd.ms-visio.template': ['.vstx', '.vstm'],
      'application/vnd.visio': ['.vsd', '.vss', '.vst'],
    },
  },
];

const VISIO_STENCIL_TYPES: FilePickerAcceptTypeLike[] = [
  {
    description: 'Visio Stencils',
    accept: {
      'application/vnd.ms-visio.stencil': ['.vssx', '.vssm'],
      'application/vnd.visio': ['.vss', '.vst'],
      'application/vnd.ms-visio.drawing': ['.vsdx'],
      'application/vnd.ms-visio.template': ['.vstx'],
    },
  },
];

const SAVE_MIME_MAP: Record<string, { mime: string; description: string }> = {
  vsdx: {
    mime: 'application/vnd.ms-visio.drawing.main+xml',
    description: 'Visio Drawing (*.vsdx)',
  },
  vssx: {
    mime: 'application/vnd.ms-visio.stencil.main+xml',
    description: 'Visio Stencil (*.vssx)',
  },
  vstx: {
    mime: 'application/vnd.ms-visio.template.main+xml',
    description: 'Visio Template (*.vstx)',
  },
  vsdm: {
    mime: 'application/vnd.ms-visio.drawing.macroEnabled.main+xml',
    description: 'Visio Macro-Enabled Drawing (*.vsdm)',
  },
  vssm: {
    mime: 'application/vnd.ms-visio.stencil.macroEnabled.main+xml',
    description: 'Visio Macro-Enabled Stencil (*.vssm)',
  },
  vstm: {
    mime: 'application/vnd.ms-visio.template.macroEnabled.main+xml',
    description: 'Visio Macro-Enabled Template (*.vstm)',
  },
  pdf: {
    mime: 'application/pdf',
    description: 'PDF Document (*.pdf)',
  },
  svg: {
    mime: 'image/svg+xml',
    description: 'SVG Vector Image (*.svg)',
  },
  png: {
    mime: 'image/png',
    description: 'PNG Image (*.png)',
  },
};

let activeFileHandle: FileSystemFileHandleLike | null = null;

function getFileSystemWindow(): FileSystemAccessWindow | null {
  if (typeof window === 'undefined') return null;
  return window as unknown as FileSystemAccessWindow;
}

function isAbortError(err: unknown): boolean {
  if (typeof DOMException !== 'undefined' && err instanceof DOMException) {
    return err.name === 'AbortError';
  }
  return err instanceof Error && err.name === 'AbortError';
}

function normalizeExt(formatExt: string): string {
  return formatExt.trim().replace(/^\.+/, '').toLowerCase() || 'vsdx';
}

function buildSaveTypes(formatExt: string): { types: FilePickerAcceptTypeLike[]; mime: string } {
  const ext = normalizeExt(formatExt);
  const entry = SAVE_MIME_MAP[ext];
  if (entry) {
    return {
      mime: entry.mime,
      types: [
        {
          description: entry.description,
          accept: { [entry.mime]: [`.${ext}`] },
        },
      ],
    };
  }
  return {
    mime: 'application/octet-stream',
    types: [
      {
        description: `${ext.toUpperCase()} File (*.${ext})`,
        accept: { 'application/octet-stream': [`.${ext}`] },
      },
    ],
  };
}

export function getActiveFileHandle(): FileSystemFileHandleLike | null {
  return activeFileHandle;
}

export function setActiveFileHandle(handle: FileSystemFileHandleLike | null): void {
  activeFileHandle = handle;
}

export function clearActiveFileHandle(): void {
  activeFileHandle = null;
}

export function supportsFileSystemAccess(): boolean {
  const win = getFileSystemWindow();
  return win !== null && typeof win.showSaveFilePicker === 'function';
}

export function supportsOpenFilePicker(): boolean {
  const win = getFileSystemWindow();
  return win !== null && typeof win.showOpenFilePicker === 'function';
}

/**
 * Open a Visio file using the native File System Access picker when supported.
 * Returns `undefined` when unavailable so callers can fall back to `<input type="file">`.
 * Returns `null` when the user cancels the dialog.
 */
export async function openFileWithPicker(): Promise<OpenFilePickerResult | null | undefined> {
  const win = getFileSystemWindow();
  if (!win || typeof win.showOpenFilePicker !== 'function') {
    return undefined;
  }

  try {
    const handles = await win.showOpenFilePicker({
      multiple: false,
      types: VISIO_OPEN_TYPES,
    });
    const handle = handles[0];
    if (!handle) {
      return null;
    }
    const file = await handle.getFile();
    setActiveFileHandle(handle);
    void recordRecentFile({
      fileName: file.name,
      sizeBytes: file.size,
      handle,
    });
    return { file, handle };
  } catch (err) {
    if (isAbortError(err)) {
      return null;
    }
    return undefined;
  }
}

/**
 * Open a Visio stencil file using the native File System Access picker when supported.
 * Does NOT overwrite `activeFileHandle` (which belongs to the active drawing).
 */
export async function openStencilWithPicker(): Promise<OpenFilePickerResult | null | undefined> {
  const win = getFileSystemWindow();
  if (!win || typeof win.showOpenFilePicker !== 'function') {
    return undefined;
  }

  try {
    const handles = await win.showOpenFilePicker({
      multiple: false,
      types: VISIO_STENCIL_TYPES,
    });
    const handle = handles[0];
    if (!handle) {
      return null;
    }
    const file = await handle.getFile();
    return { file, handle };
  } catch (err) {
    if (isAbortError(err)) {
      return null;
    }
    return undefined;
  }
}

export function triggerFallbackDownload(
  bytes: BlobPart | Uint8Array,
  fileName: string,
  mime = 'application/octet-stream',
): void {
  if (typeof document === 'undefined' || typeof URL === 'undefined') return;
  let payload: BlobPart;
  if (bytes instanceof Uint8Array) {
    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    payload = copy;
  } else {
    payload = bytes;
  }
  const blob = new Blob([payload], { type: mime });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/**
 * Save bytes using the native OS Save dialog when supported (defaulting to the active
 * file handle's folder so overwrite/rename works naturally). Falls back to a browser
 * download when unsupported or blocked by security constraints.
 */
export async function saveBytesWithPicker(
  bytes: Uint8Array,
  suggestedName: string,
  formatExt: string,
): Promise<SaveFileResult> {
  const { types, mime } = buildSaveTypes(formatExt);
  const copy = new Uint8Array(bytes);
  const win = getFileSystemWindow();

  if (!win || typeof win.showSaveFilePicker !== 'function') {
    triggerFallbackDownload(copy, suggestedName, mime);
    return { saved: true, fileName: suggestedName, method: 'download' };
  }

  let handle: FileSystemFileHandleLike;
  try {
    try {
      handle = await win.showSaveFilePicker({
        suggestedName,
        startIn: activeFileHandle ?? 'documents',
        types,
      });
    } catch (err) {
      if (isAbortError(err)) {
        return { saved: false, fileName: suggestedName, method: 'cancelled' };
      }
      if (err instanceof TypeError) {
        // Retry once without startIn if the previous handle or keyword is rejected.
        handle = await win.showSaveFilePicker({
          suggestedName,
          types,
        });
      } else {
        throw err;
      }
    }

    const writable = await handle.createWritable();
    await writable.write(copy);
    await writable.close();
    setActiveFileHandle(handle);
    const savedName = handle.name || suggestedName;
    void recordRecentFile({
      fileName: savedName,
      sizeBytes: copy.byteLength,
      handle,
    });
    return { saved: true, fileName: savedName, method: 'picker' };
  } catch (err) {
    if (isAbortError(err)) {
      return { saved: false, fileName: suggestedName, method: 'cancelled' };
    }
    triggerFallbackDownload(copy, suggestedName, mime);
    return { saved: true, fileName: suggestedName, method: 'download' };
  }
}
