import { useId, useMemo, useRef, useState, type ChangeEvent } from 'react';
import {
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Database,
  Play,
  Plus,
  Settings2,
  SlidersHorizontal,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { findShapeChain } from '@/core/geometry/transforms';
import { resolveEffectiveSections } from '@/core/shapesheet/inheritance';
import {
  collectShapeActionGroups,
  type ShapeActionGroup,
} from '@/core/shapesheet/shapeActions';
import {
  dateToVisioSerial,
  formatMeasurement,
  visioSerialToDate,
} from '@/core/units/units';
import { useEditorStore, type CsvImportSummary } from '@/store/useEditorStore';
import type { VDocument, VRow, VShape } from '@/types/visio';

const PROPERTY_TYPE_OPTIONS: ReadonlyArray<{ code: number; label: string; hint: string }> = [
  { code: 0, label: 'String', hint: 'Free-form text value' },
  { code: 1, label: 'Fixed List', hint: 'Semicolon-separated options (e.g. Low;Medium;High)' },
  { code: 2, label: 'Number', hint: 'Numeric value' },
  { code: 3, label: 'Boolean', hint: 'True / False flag' },
  { code: 4, label: 'Variable List', hint: 'Semicolon-separated suggestions; custom text allowed' },
  { code: 5, label: 'Date', hint: 'Calendar date (YYYY-MM-DD)' },
  { code: 6, label: 'Duration', hint: 'Elapsed duration (e.g. 1.5 ed., 4 eh.)' },
  { code: 7, label: 'Currency', hint: 'Monetary amount ($)' },
];

function findShapeRecursive(shapes: readonly VShape[], shapeId: number): VShape | undefined {
  for (const shape of shapes) {
    if (shape.id === shapeId) return shape;
    if (shape.shapes.length > 0) {
      const nested = findShapeRecursive(shape.shapes, shapeId);
      if (nested) return nested;
    }
  }
  return undefined;
}

function getPropertyTypeCode(row: VRow): number {
  const cell = row.cells.Type;
  if (!cell) return 0;
  const num = typeof cell.numericValue === 'number' ? cell.numericValue : Number(cell.value);
  if (Number.isInteger(num) && num >= 0 && num <= 7) return num;
  return 0;
}

function parseListOptions(format: string): string[] {
  if (!format.trim()) return [];
  return format
    .split(';')
    .map((item) => item.trim())
    .filter((item) => item.length > 0);
}

function toBooleanValue(raw: string): boolean {
  const normalized = raw.trim().toLowerCase();
  return normalized === 'true' || normalized === '1' || normalized === 'yes';
}

function toDateInputValue(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) return trimmed;
  if (/^\d{4}-\d{2}-\d{2}[T\s]/.test(trimmed)) return trimmed.slice(0, 10);

  const asSerial = Number(trimmed);
  if (Number.isFinite(asSerial) && asSerial > 0 && asSerial < 200000) {
    const date = visioSerialToDate(asSerial);
    if (!Number.isNaN(date.getTime())) {
      const yyyy = String(date.getUTCFullYear()).padStart(4, '0');
      const mm = String(date.getUTCMonth() + 1).padStart(2, '0');
      const dd = String(date.getUTCDate()).padStart(2, '0');
      return `${yyyy}-${mm}-${dd}`;
    }
  }

  const parsed = new Date(trimmed);
  if (!Number.isNaN(parsed.getTime())) {
    const yyyy = String(parsed.getUTCFullYear()).padStart(4, '0');
    const mm = String(parsed.getUTCMonth() + 1).padStart(2, '0');
    const dd = String(parsed.getUTCDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  }
  return '';
}

function toCurrencyInputValue(raw: string): string {
  return raw.replace(/[$,\s]/g, '');
}

function sanitizePropName(input: string): string {
  const cleaned = input.trim().replace(/[^A-Za-z0-9_]/g, '_');
  if (!cleaned) return 'Prop_New';
  return /^[0-9]/.test(cleaned) ? `Prop_${cleaned}` : cleaned;
}

function isSimpleLiteralFormula(formula: string | undefined): boolean {
  if (!formula) return true;
  const trimmed = formula.trim();
  if (trimmed === '' || /^no\s+formula$/i.test(trimmed) || /^inh$/i.test(trimmed)) {
    return true;
  }
  if (/^(true|false)$/i.test(trimmed)) {
    return true;
  }
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?(?:\s*(?:in|in\.|mm|cm|m|ft|pt|deg|rad|%|"))?$/i.test(trimmed)) {
    return true;
  }
  if (/^"(?:[^"]|"")*"$/.test(trimmed)) {
    return true;
  }
  return false;
}

interface EffectiveUserRowEntry {
  row: VRow;
  origin: 'local' | 'master';
  rowName: string;
}

function getVisibleUserRows(doc: VDocument, shape: VShape): EffectiveUserRowEntry[] {
  const effective = resolveEffectiveSections(doc, shape);
  const userSection = effective.User;
  if (!userSection) return [];

  const rows: EffectiveUserRowEntry[] = [];
  userSection.rows.forEach(({ row, origin }, idx) => {
    if (row.del === true) return;
    const rowName = row.name ?? `Row_${row.index ?? idx + 1}`;
    if (rowName === 'RouteWaypoints') return;
    rows.push({ row, origin, rowName });
  });
  return rows;
}

interface DefineShapeDataModalProps {
  shape: VShape;
  existingRows: Array<{ row: VRow; origin: 'local' | 'master' }>;
  onClose: () => void;
  onAdd: (
    name: string,
    label: string,
    typeCode: number,
    value: string,
    format: string,
    prompt: string,
  ) => void;
  onDelete: (rowName: string) => void;
}

function DefineShapeDataModal({
  shape,
  existingRows,
  onClose,
  onAdd,
  onDelete,
}: DefineShapeDataModalProps) {
  const [label, setLabel] = useState('');
  const [name, setName] = useState('');
  const [nameTouched, setNameTouched] = useState(false);
  const [typeCode, setTypeCode] = useState(0);
  const [format, setFormat] = useState('');
  const [prompt, setPrompt] = useState('');
  const [defaultValue, setDefaultValue] = useState('');
  const [error, setError] = useState<string | null>(null);

  const typeMeta = PROPERTY_TYPE_OPTIONS.find((opt) => opt.code === typeCode) ?? PROPERTY_TYPE_OPTIONS[0];
  const needsFormat = typeCode === 1 || typeCode === 4;

  const handleLabelChange = (nextLabel: string) => {
    setLabel(nextLabel);
    if (!nameTouched) {
      setName(nextLabel.trim() ? sanitizePropName(nextLabel) : '');
    }
    setError(null);
  };

  const handleAdd = () => {
    const cleanLabel = label.trim();
    const cleanName = sanitizePropName(name || cleanLabel);
    if (!cleanLabel) {
      setError('Label is required.');
      return;
    }
    if (existingRows.some(({ row }) => (row.name ?? '') === cleanName)) {
      setError(`Property name "${cleanName}" already exists.`);
      return;
    }
    const val = typeCode === 3 ? (defaultValue || 'FALSE') : defaultValue;
    onAdd(cleanName, cleanLabel, typeCode, val, format.trim(), prompt.trim());
    setLabel('');
    setName('');
    setNameTouched(false);
    setTypeCode(0);
    setFormat('');
    setPrompt('');
    setDefaultValue('');
    setError(null);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Define Shape Data"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="flex max-h-[85vh] w-full max-w-[540px] flex-col border border-[#8A8886] bg-[#FAF9F8] shadow-xl">
        {/* Header */}
        <div className="flex h-8 shrink-0 items-center justify-between bg-[#2B579A] px-3 text-white">
          <div className="flex items-center gap-1.5 text-[12px] font-semibold">
            <Settings2 className="h-3.5 w-3.5" />
            Define Shape Data — {shape.name}
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded p-0.5 hover:bg-[#1E447E]"
            title="Close"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>

        <div className="flex-1 space-y-3 overflow-y-auto p-3 text-[11px]">
          {/* Existing rows */}
          <div className="space-y-1">
            <div className="font-semibold text-[#323130]">
              Existing Fields ({existingRows.length})
            </div>
            {existingRows.length === 0 ? (
              <div className="border border-[#D2D0CE] bg-white px-2 py-2 text-[#605E5C]">
                No Shape Data fields defined on this shape yet.
              </div>
            ) : (
              <div className="max-h-40 overflow-y-auto border border-[#D2D0CE] bg-white">
                <table className="w-full border-collapse text-[11px]">
                  <thead className="sticky top-0 bg-[#F3F2F1] text-left text-[#323130]">
                    <tr>
                      <th className="border-b border-[#D2D0CE] px-2 py-1 font-semibold">Label</th>
                      <th className="border-b border-[#D2D0CE] px-2 py-1 font-semibold">Name</th>
                      <th className="border-b border-[#D2D0CE] px-2 py-1 font-semibold">Type</th>
                      <th className="border-b border-[#D2D0CE] px-2 py-1 font-semibold">Value</th>
                      <th className="w-8 border-b border-[#D2D0CE] px-1 py-1 text-center" />
                    </tr>
                  </thead>
                  <tbody>
                    {existingRows.map(({ row, origin }, idx) => {
                      const rowName = row.name ?? `Row_${row.index ?? idx + 1}`;
                      const typeIdx = getPropertyTypeCode(row);
                      const typeLabel = PROPERTY_TYPE_OPTIONS[typeIdx]?.label ?? 'String';
                      return (
                        <tr key={rowName} className="hover:bg-[#F3F2F1]">
                          <td className="border-b border-[#EDEBE9] px-2 py-1 text-[#201F1E]">
                            {row.cells.Label?.value || rowName}
                          </td>
                          <td className="border-b border-[#EDEBE9] px-2 py-1 font-mono text-[10px] text-[#605E5C]">
                            {rowName}
                          </td>
                          <td className="border-b border-[#EDEBE9] px-2 py-1 text-[#605E5C]">
                            {typeLabel}
                          </td>
                          <td className="max-w-[110px] truncate border-b border-[#EDEBE9] px-2 py-1 text-[#323130]">
                            {row.cells.Value?.value ?? ''}
                          </td>
                          <td className="border-b border-[#EDEBE9] px-1 py-1 text-center">
                            {origin === 'local' ? (
                              <button
                                type="button"
                                onClick={() => onDelete(rowName)}
                                className="rounded p-0.5 text-[#A4262C] hover:bg-[#FDE7E9]"
                                title={`Delete "${rowName}"`}
                              >
                                <Trash2 className="h-3 w-3" />
                              </button>
                            ) : (
                              <span
                                className="inline-block rounded bg-[#EDEBE9] px-1 text-[9px] font-semibold text-[#605E5C]"
                                title="Inherited from Master"
                              >
                                M
                              </span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </div>

          {/* Add new field form */}
          <div className="space-y-2 border border-[#D2D0CE] bg-white p-2.5">
            <div className="flex items-center gap-1 font-semibold text-[#2B579A]">
              <Plus className="h-3.5 w-3.5" />
              Add New Field
            </div>

            <div className="grid grid-cols-[90px_1fr] items-center gap-x-2 gap-y-1.5">
              <label className="text-[#605E5C]" htmlFor="def-sd-label">
                Label
              </label>
              <input
                id="def-sd-label"
                type="text"
                value={label}
                onChange={(e) => handleLabelChange(e.target.value)}
                placeholder="e.g. Owner, Asset Tag, Due Date"
                className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[11px] outline-none focus:border-[#2B579A]"
              />

              <label className="text-[#605E5C]" htmlFor="def-sd-name">
                Name
              </label>
              <input
                id="def-sd-name"
                type="text"
                value={name}
                onChange={(e) => {
                  setNameTouched(true);
                  setName(e.target.value);
                  setError(null);
                }}
                placeholder="PropName (no spaces)"
                className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 font-mono text-[11px] outline-none focus:border-[#2B579A]"
              />

              <label className="text-[#605E5C]" htmlFor="def-sd-type">
                Type
              </label>
              <div className="flex flex-col gap-0.5">
                <select
                  id="def-sd-type"
                  value={typeCode}
                  onChange={(e) => setTypeCode(Number(e.target.value))}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[11px] outline-none focus:border-[#2B579A]"
                >
                  {PROPERTY_TYPE_OPTIONS.map((opt) => (
                    <option key={opt.code} value={opt.code}>
                      {opt.code} — {opt.label}
                    </option>
                  ))}
                </select>
                <span className="text-[10px] text-[#605E5C]">{typeMeta.hint}</span>
              </div>

              <label className="text-[#605E5C]" htmlFor="def-sd-format">
                Format
              </label>
              <input
                id="def-sd-format"
                type="text"
                value={format}
                onChange={(e) => setFormat(e.target.value)}
                placeholder={needsFormat ? 'Option1;Option2;Option3' : 'Optional format mask'}
                className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[11px] outline-none focus:border-[#2B579A]"
              />

              <label className="text-[#605E5C]" htmlFor="def-sd-prompt">
                Prompt
              </label>
              <input
                id="def-sd-prompt"
                type="text"
                value={prompt}
                onChange={(e) => setPrompt(e.target.value)}
                placeholder="Tooltip or help prompt"
                className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[11px] outline-none focus:border-[#2B579A]"
              />

              <label className="text-[#605E5C]" htmlFor="def-sd-value">
                Default Value
              </label>
              {typeCode === 3 ? (
                <select
                  id="def-sd-value"
                  value={defaultValue || 'FALSE'}
                  onChange={(e) => setDefaultValue(e.target.value)}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[11px] outline-none focus:border-[#2B579A]"
                >
                  <option value="FALSE">No (FALSE)</option>
                  <option value="TRUE">Yes (TRUE)</option>
                </select>
              ) : typeCode === 5 ? (
                <input
                  id="def-sd-value"
                  type="date"
                  value={defaultValue}
                  onChange={(e) => setDefaultValue(e.target.value)}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[11px] outline-none focus:border-[#2B579A]"
                />
              ) : typeCode === 2 || typeCode === 7 ? (
                <input
                  id="def-sd-value"
                  type="number"
                  step="any"
                  value={defaultValue}
                  onChange={(e) => setDefaultValue(e.target.value)}
                  placeholder={typeCode === 7 ? '0.00' : '0'}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[11px] outline-none focus:border-[#2B579A]"
                />
              ) : (
                <input
                  id="def-sd-value"
                  type="text"
                  value={defaultValue}
                  onChange={(e) => setDefaultValue(e.target.value)}
                  placeholder={typeCode === 6 ? '1.5 ed.' : 'Initial value'}
                  className="h-6 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[11px] outline-none focus:border-[#2B579A]"
                />
              )}
            </div>

            {error && (
              <div className="rounded-[2px] border border-[#F1707B] bg-[#FDE7E9] px-2 py-1 text-[11px] text-[#A4262C]">
                {error}
              </div>
            )}

            <div className="flex justify-end pt-1">
              <button
                type="button"
                onClick={handleAdd}
                className="flex h-6 items-center gap-1 rounded-[2px] bg-[#2B579A] px-2.5 text-[11px] font-medium text-white hover:bg-[#1E447E]"
              >
                <Plus className="h-3 w-3" />
                Add Field
              </button>
            </div>
          </div>
        </div>

        {/* Footer */}
        <div className="flex shrink-0 items-center justify-end gap-2 border-t border-[#D2D0CE] bg-[#F3F2F1] px-3 py-2">
          <button
            type="button"
            onClick={onClose}
            className="h-6 rounded-[2px] border border-[#8A8886] bg-white px-3 text-[11px] text-[#201F1E] hover:bg-[#EDEBE9]"
          >
            Done
          </button>
        </div>
      </div>
    </div>
  );
}

interface PropertyFieldEditorProps {
  row: VRow;
  rowName: string;
  datalistId: string;
  onChange: (value: string) => void;
}

function PropertyFieldEditor({ row, rowName, datalistId, onChange }: PropertyFieldEditorProps) {
  const typeCode = getPropertyTypeCode(row);
  const rawValue = row.cells.Value?.value ?? '';
  const format = row.cells.Format?.value ?? '';
  const prompt = row.cells.Prompt?.value ?? '';
  const inputTitle = prompt || `${row.cells.Label?.value || rowName}`;

  const baseClass =
    'h-6 w-full rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[11px] text-[#201F1E] outline-none focus:border-[#2B579A]';

  switch (typeCode) {
    // 1: Fixed List
    case 1: {
      const options = parseListOptions(format);
      const hasCurrent = options.length === 0 || options.includes(rawValue) || rawValue === '';
      return (
        <select
          value={rawValue}
          onChange={(e) => onChange(e.target.value)}
          title={inputTitle}
          className={baseClass}
        >
          <option value="">-- Select --</option>
          {!hasCurrent && <option value={rawValue}>{rawValue}</option>}
          {options.map((opt) => (
            <option key={opt} value={opt}>
              {opt}
            </option>
          ))}
        </select>
      );
    }

    // 2: Number
    case 2:
      return (
        <input
          type="number"
          step="any"
          value={rawValue}
          onChange={(e) => onChange(e.target.value)}
          title={inputTitle}
          placeholder="0"
          className={baseClass}
        />
      );

    // 3: Boolean
    case 3: {
      const checked = toBooleanValue(rawValue);
      return (
        <div className="flex h-6 items-center gap-1.5" title={inputTitle}>
          <input
            type="checkbox"
            checked={checked}
            onChange={(e) => onChange(e.target.checked ? 'TRUE' : 'FALSE')}
            className="h-3.5 w-3.5 accent-[#2B579A]"
          />
          <select
            value={checked ? 'TRUE' : 'FALSE'}
            onChange={(e) => onChange(e.target.value)}
            className="h-6 flex-1 rounded-[2px] border border-[#C8C6C4] bg-white px-1 text-[11px] text-[#201F1E] outline-none focus:border-[#2B579A]"
          >
            <option value="TRUE">Yes</option>
            <option value="FALSE">No</option>
          </select>
        </div>
      );
    }

    // 4: Variable List
    case 4: {
      const options = parseListOptions(format);
      return (
        <>
          <input
            type="text"
            list={datalistId}
            value={rawValue}
            onChange={(e) => onChange(e.target.value)}
            title={inputTitle}
            placeholder="Type or choose..."
            className={baseClass}
          />
          <datalist id={datalistId}>
            {options.map((opt) => (
              <option key={opt} value={opt} />
            ))}
          </datalist>
        </>
      );
    }

    // 5: Date
    case 5: {
      const dateValue = toDateInputValue(rawValue);
      return (
        <input
          type="date"
          value={dateValue}
          onChange={(e) => {
            const iso = e.target.value;
            if (!iso) {
              onChange('');
              return;
            }
            // Keep clean ISO YYYY-MM-DD so ShapeSheet & HTML input stay lossless
            const parts = iso.split('-').map(Number);
            if (parts.length === 3 && parts.every(Number.isFinite)) {
              const dt = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
              // Ensure serial is valid, emit formatted ISO string
              const serial = dateToVisioSerial(dt);
              onChange(formatMeasurement(serial, 'DATE'));
            } else {
              onChange(iso);
            }
          }}
          title={inputTitle}
          className={baseClass}
        />
      );
    }

    // 6: Duration
    case 6:
      return (
        <input
          type="text"
          value={rawValue}
          onChange={(e) => onChange(e.target.value)}
          title={inputTitle}
          placeholder="e.g. 1.5 ed."
          className={baseClass}
        />
      );

    // 7: Currency
    case 7:
      return (
        <div className="flex h-6 items-center overflow-hidden rounded-[2px] border border-[#C8C6C4] bg-white focus-within:border-[#2B579A]">
          <span className="flex h-full items-center border-r border-[#EDEBE9] bg-[#F3F2F1] px-1.5 text-[11px] font-medium text-[#605E5C]">
            $
          </span>
          <input
            type="number"
            step="0.01"
            value={toCurrencyInputValue(rawValue)}
            onChange={(e) => onChange(e.target.value)}
            title={inputTitle}
            placeholder="0.00"
            className="h-full w-full bg-white px-1.5 text-[11px] text-[#201F1E] outline-none"
          />
        </div>
      );

    // 0: String (default)
    default:
      return (
        <input
          type="text"
          value={rawValue}
          onChange={(e) => onChange(e.target.value)}
          title={inputTitle}
          className={baseClass}
        />
      );
  }
}

function UserParameterEditor({
  row,
  rowName,
  onChange,
}: {
  row: VRow;
  rowName: string;
  onChange: (value: string) => void;
}) {
  const valCell = row.cells.Value;
  const rawVal = valCell?.value ?? '';
  const formula = valCell?.formula;
  const prompt = row.cells.Prompt?.value;
  const inputTitle = prompt || rowName;

  if (!isSimpleLiteralFormula(formula)) {
    return (
      <div
        className="flex h-6 min-w-0 items-center justify-between gap-1.5 rounded-[2px] border border-[#EDEBE9] bg-[#FAF9F8] px-1.5 text-[11px] text-[#605E5C]"
        title={`${rowName} = ${formula}`}
      >
        <span className="truncate font-mono text-[10px]">{rawVal || '—'}</span>
        <span className="shrink-0 rounded-[2px] bg-[#E1ECFA] px-1 py-0 text-[9px] font-semibold italic text-[#2B579A]">
          fx
        </span>
      </div>
    );
  }

  const unitUpper = (valCell?.unit ?? '').toUpperCase();
  const isBoolName = /^(Is|Has|Show|Hide|Bevel)/i.test(rowName) || rowName === 'ConnectorMode';
  const isBoolVal = /^(0|1|true|false)$/i.test(rawVal.trim());
  const isBool = unitUpper === 'BOOL' || (isBoolName && isBoolVal);

  const baseClass =
    'h-6 w-full rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[11px] text-[#201F1E] outline-none focus:border-[#2B579A]';

  if (isBool) {
    const checked = toBooleanValue(rawVal);
    return (
      <label className="flex h-6 cursor-pointer items-center gap-1.5" title={inputTitle}>
        <input
          type="checkbox"
          checked={checked}
          onChange={(e) => onChange(e.target.checked ? 'TRUE' : 'FALSE')}
          className="h-3.5 w-3.5 accent-[#2B579A]"
        />
        <span className="text-[11px] text-[#323130]">{checked ? 'True' : 'False'}</span>
      </label>
    );
  }

  const isNumeric =
    unitUpper !== 'STR' &&
    ((typeof valCell?.numericValue === 'number' && Number.isFinite(valCell.numericValue)) ||
      /^(RUCount|PinCount|WidthScale|MinRUCount|MaxRUCount)$/i.test(rowName) ||
      (rawVal.trim() !== '' && Number.isFinite(Number(rawVal.trim()))));

  if (isNumeric) {
    const displayNum =
      typeof valCell?.numericValue === 'number' && Number.isFinite(valCell.numericValue)
        ? String(valCell.numericValue)
        : rawVal;
    return (
      <input
        type="number"
        step="any"
        value={displayNum}
        onChange={(e) => onChange(e.target.value)}
        title={inputTitle}
        className={baseClass}
      />
    );
  }

  return (
    <input
      type="text"
      value={rawVal}
      onChange={(e) => onChange(e.target.value)}
      title={inputTitle}
      className={baseClass}
    />
  );
}

export interface ShapeDataPaneProps {
  embedded?: boolean;
}

export function ShapeDataPane({ embedded = false }: ShapeDataPaneProps) {
  const doc = useEditorStore((s) => s.doc);
  const activePageId = useEditorStore((s) => s.activePageId);
  const selectedShapeIds = useEditorStore((s) => s.selectedShapeIds);
  const addShapeDataRow = useEditorStore((s) => s.addShapeDataRow);
  const updateShapeDataValue = useEditorStore((s) => s.updateShapeDataValue);
  const deleteShapeDataRow = useEditorStore((s) => s.deleteShapeDataRow);
  const importShapeDataCsv = useEditorStore((s) => s.importShapeDataCsv);
  const updateUserCell = useEditorStore((s) => s.updateUserCell);
  const executeShapeAction = useEditorStore((s) => s.executeShapeAction);

  const [defineOpen, setDefineOpen] = useState(false);
  const [actionsExpanded, setActionsExpanded] = useState(false);
  const [fieldsExpanded, setFieldsExpanded] = useState(false);
  const [userExpanded, setUserExpanded] = useState(false);
  const [csvSummary, setCsvSummary] = useState<CsvImportSummary | null>(null);
  const [csvError, setCsvError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const idPrefix = useId();

  const page = useMemo(
    () => doc.pages.find((p) => p.id === activePageId) ?? doc.pages[0],
    [doc.pages, activePageId],
  );

  const shape = useMemo(
    () => (page && selectedShapeIds[0] !== undefined ? findShapeRecursive(page.shapes, selectedShapeIds[0]) : undefined),
    [page, selectedShapeIds],
  );

  const propertyEntries = useMemo(() => {
    if (!shape) return [];
    return resolveEffectiveSections(doc, shape).Property?.rows ?? [];
  }, [doc, shape]);

  const userTarget = useMemo<{ shape: VShape; rows: EffectiveUserRowEntry[] } | null>(() => {
    if (!shape) return null;
    const directRows = getVisibleUserRows(doc, shape);
    if (directRows.length > 0) return { shape, rows: directRows };
    if (shape.type === 'Group' && shape.shapes.length > 0) {
      for (const child of shape.shapes) {
        const childRows = getVisibleUserRows(doc, child);
        if (childRows.length > 0) return { shape: child, rows: childRows };
      }
    }
    return null;
  }, [doc, shape]);

  const actionGroups = useMemo<ShapeActionGroup[]>(() => {
    if (!page || !shape) return [];
    const chain = findShapeChain(page.shapes, shape.id) ?? undefined;
    return collectShapeActionGroups(doc, shape, chain);
  }, [doc, page, shape]);

  const totalActionCount = useMemo(
    () => actionGroups.reduce((sum, group) => sum + group.actions.length, 0),
    [actionGroups],
  );

  const handleCsvFileChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;

    try {
      const text = await file.text();
      const summary = importShapeDataCsv(text);
      setCsvError(null);
      setCsvSummary(summary);
    } catch (err) {
      setCsvSummary(null);
      setCsvError(err instanceof Error ? err.message : 'Failed to read CSV file.');
    }
  };

  return (
    <div className="flex h-full flex-col text-[11px]">
      {/* Toolbar */}
      <div
        className={`flex shrink-0 items-center gap-1 border-b border-[#D2D0CE] px-2 py-1.5 ${
          embedded ? 'justify-end bg-[#FAF9F8]' : 'justify-between bg-[#F3F2F1]'
        }`}
      >
        {!embedded && (
          <div className="flex items-center gap-1 truncate font-semibold text-[#323130]">
            <Database className="h-3.5 w-3.5 shrink-0 text-[#2B579A]" />
            <span className="truncate">{shape ? shape.name : 'Shape Data'}</span>
          </div>
        )}
        <div className="flex shrink-0 items-center gap-1">
          <button
            type="button"
            onClick={() => fileInputRef.current?.click()}
            className="flex h-5 items-center gap-1 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[10px] font-medium text-[#201F1E] hover:border-[#2B579A] hover:bg-[#E1ECFA]"
            title="Import Shape Data from CSV"
          >
            <Upload className="h-3 w-3 text-[#2B579A]" />
            Import CSV...
          </button>
          <button
            type="button"
            disabled={!shape}
            onClick={() => setDefineOpen(true)}
            className="flex h-5 items-center gap-1 rounded-[2px] border border-[#C8C6C4] bg-white px-1.5 text-[10px] font-medium text-[#201F1E] hover:border-[#2B579A] hover:bg-[#E1ECFA] disabled:cursor-not-allowed disabled:opacity-50"
            title="Define Shape Data fields"
          >
            <Settings2 className="h-3 w-3 text-[#2B579A]" />
            Define...
          </button>
        </div>
        <input
          ref={fileInputRef}
          type="file"
          accept=".csv,text/csv"
          onChange={handleCsvFileChange}
          className="hidden"
        />
      </div>

      {/* CSV Summary / Error Banner */}
      {csvSummary && (
        <div className="flex shrink-0 items-start justify-between gap-1.5 border-b border-[#B7DFB9] bg-[#EFF6EE] px-2 py-1.5 text-[10px] text-[#107C10]">
          <div className="flex items-start gap-1">
            <CheckCircle2 className="mt-0.5 h-3 w-3 shrink-0" />
            <span>
              CSV imported: <strong>{csvSummary.matched}</strong> matched shape(s),{' '}
              <strong>{csvSummary.updated}</strong> field(s) updated ({csvSummary.rowsParsed} rows).
            </span>
          </div>
          <button
            type="button"
            onClick={() => setCsvSummary(null)}
            className="rounded p-0.5 hover:bg-[#DFF0DF]"
            aria-label="Dismiss summary"
          >
            <X className="h-3 w-3" />
          </button>
        </div>
      )}

      {csvError && (
        <div className="flex shrink-0 items-start justify-between gap-1.5 border-b border-[#F1707B] bg-[#FDE7E9] px-2 py-1.5 text-[10px] text-[#A4262C]">
          <span>CSV error: {csvError}</span>
          <button
            type="button"
            onClick={() => setCsvError(null)}
            className="rounded p-0.5 hover:bg-[#FBD0D5]"
            aria-label="Dismiss error"
          >
            <X className="h-3 w-3" />
          </button>
        </div>
      )}

      {/* Body */}
      <div className="flex-1 space-y-2.5 overflow-y-auto p-2.5">
        {!shape ? (
          <div className="space-y-2 py-4 text-center text-[#605E5C]">
            <p>Select a shape to view or edit its Shape Data.</p>
            <p className="text-[10px]">
              You can also use <strong>Import CSV...</strong> to link external rows by shape ID,
              name, text, or matching field value.
            </p>
          </div>
        ) : (
          <>
            {selectedShapeIds.length > 1 && (
              <div className="rounded-[2px] border border-[#C7E0F4] bg-[#E1ECFA] px-2 py-1 text-[10px] text-[#1E447E]">
                Showing properties for first selected shape ({selectedShapeIds.length} selected).
              </div>
            )}

            {/* Collapsible Shape Actions section */}
            {actionGroups.length > 0 && (
              <div className="border border-[#D2D0CE] bg-white">
                <button
                  type="button"
                  onClick={() => setActionsExpanded((prev) => !prev)}
                  aria-expanded={actionsExpanded}
                  className="flex h-7 w-full items-center gap-1 bg-[#F3F2F1] px-2 text-left text-[11px] font-semibold text-[#323130] hover:bg-[#EDEBE9]"
                >
                  {actionsExpanded ? (
                    <ChevronDown className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
                  ) : (
                    <ChevronRight className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
                  )}
                  <Play className="h-3 w-3 shrink-0 text-[#2B579A]" />
                  <span className="truncate">Shape Actions</span>
                  <span className="ml-auto rounded-full bg-[#E1DFDD] px-1.5 py-0 text-[9px] font-semibold text-[#605E5C]">
                    {totalActionCount}
                  </span>
                </button>
                {actionsExpanded && (
                  <div className="space-y-2 border-t border-[#D2D0CE] p-2">
                    {actionGroups.map((group) => (
                      <div key={group.ownerShapeId} className="space-y-1">
                        {(actionGroups.length > 1 || group.source !== 'self') && (
                          <div className="truncate text-[10px] font-medium text-[#605E5C]">
                            {group.ownerShapeName}
                          </div>
                        )}
                        <div className="flex flex-wrap gap-1">
                          {group.actions.map((action) => (
                            <button
                              key={`${group.ownerShapeId}-${String(action.rowKey)}`}
                              type="button"
                              disabled={action.disabled}
                              onClick={() => executeShapeAction(group.ownerShapeId, action.rowKey)}
                              className={`inline-flex h-6 items-center gap-1 rounded-[2px] border px-2 text-[10px] font-medium transition-colors disabled:cursor-not-allowed disabled:opacity-50 ${
                                action.checked
                                  ? 'border-[#2B579A] bg-[#E1ECFA] text-[#1E447E] hover:bg-[#D0E2F8]'
                                  : 'border-[#C8C6C4] bg-[#FAF9F8] text-[#201F1E] hover:border-[#2B579A] hover:bg-[#E1ECFA]'
                              }`}
                            >
                              {action.checked && <Check className="h-3 w-3 shrink-0" />}
                              <span className="truncate">{action.label}</span>
                            </button>
                          ))}
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            {/* Collapsible Shape Data (Property) fields section */}
            <div className="border border-[#D2D0CE] bg-white">
              <button
                type="button"
                onClick={() => setFieldsExpanded((prev) => !prev)}
                aria-expanded={fieldsExpanded}
                className="flex h-7 w-full items-center gap-1 bg-[#F3F2F1] px-2 text-left text-[11px] font-semibold text-[#323130] hover:bg-[#EDEBE9]"
              >
                {fieldsExpanded ? (
                  <ChevronDown className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
                ) : (
                  <ChevronRight className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
                )}
                <Database className="h-3 w-3 shrink-0 text-[#2B579A]" />
                <span className="truncate">Shape Data Fields</span>
                <span className="ml-auto rounded-full bg-[#E1DFDD] px-1.5 py-0 text-[9px] font-semibold text-[#605E5C]">
                  {propertyEntries.length}
                </span>
              </button>

              {fieldsExpanded &&
                (propertyEntries.length === 0 ? (
                  <div className="space-y-2 border-t border-[#D2D0CE] p-3 text-center text-[#605E5C]">
                    <p>This shape has no Shape Data fields defined.</p>
                    <button
                      type="button"
                      onClick={() => setDefineOpen(true)}
                      className="inline-flex h-6 items-center gap-1 rounded-[2px] bg-[#2B579A] px-2.5 text-[11px] font-medium text-white hover:bg-[#1E447E]"
                    >
                      <Plus className="h-3 w-3" />
                      Define Shape Data...
                    </button>
                  </div>
                ) : (
                  <div className="divide-y divide-[#EDEBE9] border-t border-[#D2D0CE]">
                    {propertyEntries.map(({ row, origin }, idx) => {
                      const rowName = row.name ?? `Row_${row.index ?? idx + 1}`;
                      const label = row.cells.Label?.value || rowName;
                      const typeCode = getPropertyTypeCode(row);
                      const typeLabel = PROPERTY_TYPE_OPTIONS[typeCode]?.label ?? 'String';
                      const datalistId = `${idPrefix}-${shape.id}-${rowName}`;
                      const prompt = row.cells.Prompt?.value;

                      return (
                        <div key={rowName} className="grid grid-cols-[100px_1fr] items-center gap-2 px-2 py-1.5">
                          <div className="min-w-0">
                            <div
                              className="truncate font-medium text-[#323130]"
                              title={`${label} (${typeLabel})${origin === 'master' ? ' — Master-inherited' : ''}${prompt ? ` — ${prompt}` : ''}`}
                            >
                              {label}
                            </div>
                            <div className="flex items-center gap-1 truncate text-[9px] text-[#8A8886]">
                              <span>{typeLabel}</span>
                              {origin === 'master' && (
                                <span
                                  className="rounded bg-[#EDEBE9] px-1 text-[8px] font-semibold text-[#605E5C]"
                                  title="Inherited from Master"
                                >
                                  M
                                </span>
                              )}
                            </div>
                          </div>
                          <PropertyFieldEditor
                            row={row}
                            rowName={rowName}
                            datalistId={datalistId}
                            onChange={(val) => updateShapeDataValue(shape.id, rowName, val)}
                          />
                        </div>
                      );
                    })}
                  </div>
                ))}
            </div>

            {/* Collapsible Custom Parameters (User) section */}
            {userTarget && userTarget.rows.length > 0 && (
              <div className="border border-[#D2D0CE] bg-white">
                <button
                  type="button"
                  onClick={() => setUserExpanded((prev) => !prev)}
                  className="flex h-7 w-full items-center gap-1 bg-[#F3F2F1] px-2 text-left text-[11px] font-semibold text-[#323130] hover:bg-[#EDEBE9]"
                >
                  {userExpanded ? (
                    <ChevronDown className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
                  ) : (
                    <ChevronRight className="h-3.5 w-3.5 shrink-0 text-[#605E5C]" />
                  )}
                  <SlidersHorizontal className="h-3 w-3 shrink-0 text-[#2B579A]" />
                  <span className="truncate">Custom Parameters (User)</span>
                  <span className="ml-auto rounded-full bg-[#E1DFDD] px-1.5 py-0 text-[9px] font-semibold text-[#605E5C]">
                    {userTarget.rows.length}
                  </span>
                </button>

                {userExpanded && (
                  <div className="divide-y divide-[#EDEBE9] border-t border-[#D2D0CE]">
                    {userTarget.rows.map(({ row, origin, rowName }) => {
                      const prompt = row.cells.Prompt?.value;
                      return (
                        <div
                          key={rowName}
                          className="grid grid-cols-[100px_1fr] items-center gap-2 px-2 py-1.5"
                        >
                          <div className="min-w-0">
                            <div
                              className="truncate font-medium text-[#323130]"
                              title={`${rowName}${origin === 'master' ? ' (Master)' : ''}${prompt ? ` — ${prompt}` : ''}`}
                            >
                              {rowName}
                            </div>
                            {origin === 'master' && (
                              <span
                                className="inline-block rounded bg-[#EDEBE9] px-1 text-[8px] font-semibold text-[#605E5C]"
                                title="Inherited from Master"
                              >
                                Master
                              </span>
                            )}
                          </div>
                          <UserParameterEditor
                            row={row}
                            rowName={rowName}
                            onChange={(val) => updateUserCell(userTarget.shape.id, rowName, val)}
                          />
                        </div>
                      );
                    })}
                  </div>
                )}
              </div>
            )}
          </>
        )}
      </div>

      {defineOpen && shape && (
        <DefineShapeDataModal
          shape={shape}
          existingRows={propertyEntries}
          onClose={() => setDefineOpen(false)}
          onAdd={(name, label, typeCode, value, format, prompt) =>
            addShapeDataRow(shape.id, name, label, typeCode, value, format, prompt)
          }
          onDelete={(rowName) => deleteShapeDataRow(shape.id, rowName)}
        />
      )}
    </div>
  );
}
