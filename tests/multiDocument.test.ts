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
});
