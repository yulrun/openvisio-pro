import { ShapeSheetWindow } from '@/components/ShapeSheet/ShapeSheetWindow';
import { useEditorStore } from '@/store/useEditorStore';

export function ShapeSheetDrawer() {
  const showShapeSheet = useEditorStore((s) => s.showShapeSheet);

  if (!showShapeSheet) return null;

  return <ShapeSheetWindow />;
}
