import { Viewport } from '@/components/Canvas/Viewport';
import { StartScreen } from '@/components/Shell/StartScreen';
import { useEditorStore } from '@/store/useEditorStore';

export function CanvasWorkspace() {
  const hasOpenDocument = useEditorStore((s) => s.hasOpenDocument);
  return hasOpenDocument ? <Viewport /> : <StartScreen />;
}
