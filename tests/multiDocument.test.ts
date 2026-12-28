import { describe, expect, it } from 'vitest';
import { createShape } from '@/core/document/factory';
import { useEditorStore } from '@/store/useEditorStore';

describe('Multi-document sessions (switch & close)', () => {
  it('opens multiple sheets, switches between them preserving independent undo stacks, and closes specific sheets', () => {
    const store = useEditorStore.getState();
    const initialCount = store.openDocuments.length;
    expect(store.hasOpenDocument).toBe(false);
    expect(initialCount).toBe(0);

    // Create Sheet A and add a shape
    store.newDocument('blank');
    const idA = useEditorStore.getState().activeDocumentId;
    useEditorStore.getState().updateDocumentMetadata({ fileName: 'SheetA.vsdx' });
    useEditorStore.getState().addShape(createShape({ id: 99, pinX: 3, pinY: 3 }));
    expect(useEditorStore.getState().canUndo).toBe(true);
    const shapesInA = useEditorStore.getState().doc.pages[0].shapes.length;

    // Create Sheet B (empty blank)
    useEditorStore.getState().newDocument('blank');
    const idB = useEditorStore.getState().activeDocumentId;
    expect(idB).not.toBe(idA);
    expect(useEditorStore.getState().canUndo).toBe(false);
    useEditorStore.getState().updateDocumentMetadata({ fileName: 'SheetB.vsdx' });
    expect(useEditorStore.getState().openDocuments.length).toBe(initialCount + 2);
    const shapesInB = useEditorStore.getState().doc.pages[0].shapes.length;
    expect(shapesInB).toBeLessThan(shapesInA);

    // Switch back to Sheet A — its shapes and undo history are preserved
    useEditorStore.getState().switchDocument(idA);
    expect(useEditorStore.getState().activeDocumentId).toBe(idA);
    expect(useEditorStore.getState().doc.metadata.fileName).toBe('SheetA.vsdx');
    expect(useEditorStore.getState().doc.pages[0].shapes.length).toBe(shapesInA);
    expect(useEditorStore.getState().canUndo).toBe(true);

    // Close Sheet B (non-active)
    useEditorStore.getState().closeDocument(idB);
    expect(useEditorStore.getState().openDocuments.some((s) => s.id === idB)).toBe(false);
    expect(useEditorStore.getState().activeDocumentId).toBe(idA);

    // Close Sheet A (active) — returns cleanly to no open document
    useEditorStore.getState().closeDocument(idA);
    expect(useEditorStore.getState().openDocuments.some((s) => s.id === idA)).toBe(false);
    expect(useEditorStore.getState().openDocuments.length).toBe(initialCount);
    expect(useEditorStore.getState().hasOpenDocument).toBe(false);
  });

  it('prompts before closing dirty documents, closes clean ones immediately, and saves by session ID', async () => {
    const store = useEditorStore.getState();
    store.newDocument('blank');
    const cleanId = useEditorStore.getState().activeDocumentId;
    expect(useEditorStore.getState().hasUnsavedChanges).toBe(false);

    // Clean document closes immediately without setting pendingCloseDocumentId
    useEditorStore.getState().requestCloseDocument(cleanId);
    expect(useEditorStore.getState().pendingCloseDocumentId).toBeNull();
    expect(useEditorStore.getState().hasOpenDocument).toBe(false);

    // Create two dirty documents
    useEditorStore.getState().newDocument('blank');
    const dirtyA = useEditorStore.getState().activeDocumentId;
    useEditorStore.getState().updateDocumentMetadata({ fileName: 'DirtyA.vsdx' });
    useEditorStore.getState().addShape(createShape({ id: 101, pinX: 2, pinY: 2 }));
    expect(useEditorStore.getState().hasUnsavedChanges).toBe(true);

    useEditorStore.getState().newDocument('blank');
    const dirtyB = useEditorStore.getState().activeDocumentId;
    useEditorStore.getState().updateDocumentMetadata({ fileName: 'DirtyB.vsdx' });
    useEditorStore.getState().addShape(createShape({ id: 102, pinX: 4, pinY: 4 }));
    expect(useEditorStore.getState().hasUnsavedChanges).toBe(true);

    // Requesting close on background dirty tab A prompts instead of closing
    useEditorStore.getState().requestCloseDocument(dirtyA);
    expect(useEditorStore.getState().pendingCloseDocumentId).toBe(dirtyA);
    expect(useEditorStore.getState().openDocuments.some((s) => s.id === dirtyA)).toBe(true);

    // Cancelling clears pendingCloseDocumentId without closing
    useEditorStore.getState().cancelCloseDocument();
    expect(useEditorStore.getState().pendingCloseDocumentId).toBeNull();
    expect(useEditorStore.getState().openDocuments.some((s) => s.id === dirtyA)).toBe(true);

    // Saving background dirty tab A by ID produces valid VSDX bytes and clears its dirty flag
    const bytesA = await useEditorStore.getState().saveDocumentBytesForId(dirtyA, 'vsdx');
    expect(bytesA.byteLength).toBeGreaterThan(100);
    const sessionA = useEditorStore.getState().openDocuments.find((s) => s.id === dirtyA);
    expect(sessionA?.hasUnsavedChanges).toBe(false);

    // Now requestCloseDocument(dirtyA) closes it immediately
    useEditorStore.getState().requestCloseDocument(dirtyA);
    expect(useEditorStore.getState().pendingCloseDocumentId).toBeNull();
    expect(useEditorStore.getState().openDocuments.some((s) => s.id === dirtyA)).toBe(false);

    // Clean up active dirtyB
    useEditorStore.getState().requestCloseDocument(dirtyB);
    expect(useEditorStore.getState().pendingCloseDocumentId).toBe(dirtyB);
    useEditorStore.getState().closeDocument(dirtyB);
    expect(useEditorStore.getState().pendingCloseDocumentId).toBeNull();
    expect(useEditorStore.getState().hasOpenDocument).toBe(false);
  });
});
