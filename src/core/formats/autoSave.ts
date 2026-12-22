/**
 * AutoSave filename formatting helper.
 *
 * Pure TypeScript core module (zero React/DOM dependencies).
 */

const EXTENSION_PATTERN = /\.([A-Za-z0-9]{1,8})$/;
const AUTOSAVE_TAG_PATTERN = /\[AutoSave\]/i;

/**
 * Format a filename with an `[AutoSave]` suffix while preserving or overriding
 * its extension and avoiding duplicate `[AutoSave]` tags.
 */
export function formatAutoSaveFileName(fileName: string, extension?: string): string {
  const trimmed = fileName.trim();
  const source = trimmed.length > 0 ? trimmed : 'Drawing1';

  const extMatch = EXTENSION_PATTERN.exec(source);
  const existingExt = extMatch?.[1];
  const base = extMatch ? source.slice(0, extMatch.index) : source;

  const explicitExt = extension?.trim().replace(/^\.+/, '');
  const ext = explicitExt && explicitExt.length > 0 ? explicitExt : existingExt || 'vsdx';

  if (AUTOSAVE_TAG_PATTERN.test(base)) {
    return `${base}.${ext}`;
  }

  return `${base} [AutoSave].${ext}`;
}
