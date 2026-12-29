import type { VDocumentMetadata, VisioUnit } from '@/types/visio';
import {
  dateToVisioSerial,
  parseMeasurement,
  visioSerialToDate,
} from '@/core/units/units';

export type FormulaErrorCode =
  | '#DIV/0!'
  | '#VALUE!'
  | '#REF!'
  | '#NAME?'
  | '#NUM!'
  | '#N/A';

export type FormulaValue =
  | { kind: 'number'; value: number; unit?: VisioUnit | string }
  | { kind: 'string'; value: string }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'point'; x: number; y: number; unit?: VisioUnit | string }
  | { kind: 'empty' }
  | { kind: 'error'; code: FormulaErrorCode };

export interface PageEvalInfo {
  pageNumber: number;
  pageCount: number;
  pageName: string;
}

export interface FunctionEvalContext {
  themeVal?: (key: string) => FormulaValue | undefined;
  transformPoint?: (
    x: number,
    y: number,
    srcSheet: string,
    dstSheet: string,
    mode: 'loctopar' | 'partoloc',
  ) => { x: number; y: number } | undefined;
  now?: () => Date;
  getDocMeta?: () => VDocumentMetadata | undefined;
  getPageInfo?: () => PageEvalInfo | undefined;
  getShapeText?: () => string | undefined;
  getMasterName?: () => string | undefined;
  getCurrentCellCachedValue?: () => FormulaValue | undefined;
  getCurrentCellName?: () => string | undefined;
}

type BuiltinFnImpl = (args: FormulaValue[], ctx?: FunctionEvalContext) => FormulaValue;

// ---------------------------------------------------------------------------
// Value Constructors & Coercion Helpers
// ---------------------------------------------------------------------------

export function numVal(
  value: number,
  unit?: VisioUnit | string,
): { kind: 'number'; value: number; unit?: VisioUnit | string } {
  const normalized = Object.is(value, -0) ? 0 : value;
  return unit !== undefined
    ? { kind: 'number', value: normalized, unit }
    : { kind: 'number', value: normalized };
}

export function strVal(value: string): { kind: 'string'; value: string } {
  return { kind: 'string', value };
}

export function boolVal(value: boolean): { kind: 'boolean'; value: boolean } {
  return { kind: 'boolean', value };
}

export function pntVal(
  x: number,
  y: number,
  unit?: VisioUnit | string,
): { kind: 'point'; x: number; y: number; unit?: VisioUnit | string } {
  const nx = Object.is(x, -0) ? 0 : x;
  const ny = Object.is(y, -0) ? 0 : y;
  return unit !== undefined
    ? { kind: 'point', x: nx, y: ny, unit }
    : { kind: 'point', x: nx, y: ny };
}

export function errVal(code: FormulaErrorCode): { kind: 'error'; code: FormulaErrorCode } {
  return { kind: 'error', code };
}

export function emptyVal(): { kind: 'empty' } {
  return { kind: 'empty' };
}

export function isErrorVal(
  val: FormulaValue,
): val is { kind: 'error'; code: FormulaErrorCode } {
  return val.kind === 'error';
}

export function asNumber(val: FormulaValue): number | null {
  switch (val.kind) {
    case 'number':
      return Number.isFinite(val.value) ? val.value : null;
    case 'boolean':
      return val.value ? 1 : 0;
    case 'empty':
      return 0;
    case 'string': {
      const trimmed = val.value.trim();
      if (trimmed === '') return 0;
      const n = Number(trimmed);
      return Number.isFinite(n) ? n : null;
    }
    case 'point':
    case 'error':
      return null;
  }
}

export function asString(val: FormulaValue): string {
  switch (val.kind) {
    case 'string':
      return val.value;
    case 'number':
      return String(Object.is(val.value, -0) ? 0 : val.value);
    case 'boolean':
      return val.value ? 'TRUE' : 'FALSE';
    case 'point':
      return `PNT(${val.x},${val.y})`;
    case 'empty':
      return '';
    case 'error':
      return val.code;
  }
}

export function asBoolean(val: FormulaValue): boolean {
  switch (val.kind) {
    case 'boolean':
      return val.value;
    case 'number':
      return val.value !== 0 && !Number.isNaN(val.value);
    case 'string': {
      const upper = val.value.trim().toUpperCase();
      return upper !== '' && upper !== '0' && upper !== 'FALSE';
    }
    case 'point':
      return val.x !== 0 || val.y !== 0;
    case 'empty':
    case 'error':
      return false;
  }
}

function clampByte(n: number): number {
  if (!Number.isFinite(n)) return 0;
  return Math.max(0, Math.min(255, Math.round(n)));
}

function byteToHex(n: number): string {
  return clampByte(n).toString(16).toUpperCase().padStart(2, '0');
}

export function formatColorHex(r: number, g: number, b: number): string {
  return `#${byteToHex(r)}${byteToHex(g)}${byteToHex(b)}`;
}

// ---------------------------------------------------------------------------
// Internal Helpers
// ---------------------------------------------------------------------------

function firstError(args: FormulaValue[]): FormulaValue | null {
  for (const arg of args) {
    if (arg.kind === 'error') return arg;
  }
  return null;
}

function unitOf(val: FormulaValue | undefined): VisioUnit | string | undefined {
  if (!val) return undefined;
  if (val.kind === 'number' || val.kind === 'point') return val.unit;
  return undefined;
}

function requireNum(val: FormulaValue | undefined): number | FormulaValue {
  if (!val) return errVal('#VALUE!');
  if (val.kind === 'error') return val;
  const n = asNumber(val);
  return n === null ? errVal('#VALUE!') : n;
}

function isErr(val: number | FormulaValue): val is FormulaValue {
  return typeof val !== 'number';
}

function parseColorRgb(val: FormulaValue): [number, number, number] | null {
  if (val.kind !== 'string') return null;
  const s = val.value.trim();

  // #RGB
  const hex3 = /^#([0-9a-f]{3})$/i.exec(s);
  if (hex3) {
    const h = hex3[1];
    return [
      parseInt(h[0] + h[0], 16),
      parseInt(h[1] + h[1], 16),
      parseInt(h[2] + h[2], 16),
    ];
  }

  // #RRGGBB or #RRGGBBAA
  const hex6 = /^#([0-9a-f]{6})(?:[0-9a-f]{2})?$/i.exec(s);
  if (hex6) {
    const h = hex6[1];
    return [
      parseInt(h.slice(0, 2), 16),
      parseInt(h.slice(2, 4), 16),
      parseInt(h.slice(4, 6), 16),
    ];
  }

  // rgb(r, g, b) or rgba(r, g, b, a)
  const rgbMatch = /^rgba?\(\s*([+-]?\d+(?:\.\d+)?)\s*,\s*([+-]?\d+(?:\.\d+)?)\s*,\s*([+-]?\d+(?:\.\d+)?)(?:\s*,\s*[+-]?\d+(?:\.\d+)?)?\s*\)$/i.exec(s);
  if (rgbMatch) {
    return [
      clampByte(Number(rgbMatch[1])),
      clampByte(Number(rgbMatch[2])),
      clampByte(Number(rgbMatch[3])),
    ];
  }

  return null;
}

/** Convert RGB (0..255) to Visio HSL (0..240). */
function rgbToVisioHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const delta = max - min;
  const l = (max + min) / 2;

  let h = 0;
  let s = 0;

  if (delta !== 0) {
    s = l > 0.5 ? delta / (2 - max - min) : delta / (max + min);
    switch (max) {
      case rn:
        h = ((gn - bn) / delta + (gn < bn ? 6 : 0)) / 6;
        break;
      case gn:
        h = ((bn - rn) / delta + 2) / 6;
        break;
      default:
        h = ((rn - gn) / delta + 4) / 6;
        break;
    }
  }

  return [Math.round(h * 240) % 240, Math.round(s * 240), Math.round(l * 240)];
}

/** Convert Visio HSL (0..240) to RGB (0..255). */
function visioHslToRgb(h240: number, s240: number, l240: number): [number, number, number] {
  const h = (((h240 % 240) + 240) % 240) / 240;
  const s = Math.max(0, Math.min(240, s240)) / 240;
  const l = Math.max(0, Math.min(240, l240)) / 240;

  if (s === 0) {
    const gray = Math.round(l * 255);
    return [gray, gray, gray];
  }

  const hueToRgb = (p: number, q: number, tRaw: number): number => {
    let t = tRaw;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };

  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [
    Math.round(hueToRgb(p, q, h + 1 / 3) * 255),
    Math.round(hueToRgb(p, q, h) * 255),
    Math.round(hueToRgb(p, q, h - 1 / 3) * 255),
  ];
}

function normalizeColorDelta(amt: number): number {
  const scaled = Math.abs(amt) <= 1 ? amt : amt / 240;
  return Math.max(-1, Math.min(1, scaled));
}

const DEFAULT_THEME_COLORS: Record<string, string> = {
  backgroundcolor: '#FFFFFF',
  backgroundcolor2: '#E7E6E6',
  textcolor: '#000000',
  textcolor2: '#44546A',
  accentcolor: '#5B9BD5',
  accentcolor1: '#5B9BD5',
  accentcolor2: '#ED7D31',
  accentcolor3: '#A5A5A5',
  accentcolor4: '#FFC000',
  accentcolor5: '#4472C4',
  accentcolor6: '#70AD47',
  darkcolor: '#000000',
  lightcolor: '#FFFFFF',
  hyperlink: '#0563C1',
  followedhyperlink: '#954F72',
  fillcolor: '#FFFFFF',
  fillcolor2: '#E7E6E6',
  linecolor: '#2B579A',
};

function resolveThemeColor(name: string, ctx?: FunctionEvalContext): string {
  const fromCtx = ctx?.themeVal?.(name);
  if (fromCtx && fromCtx.kind === 'string' && fromCtx.value.trim() !== '') {
    return fromCtx.value;
  }
  const key = name.trim().toLowerCase();
  if (Object.prototype.hasOwnProperty.call(DEFAULT_THEME_COLORS, key)) {
    return DEFAULT_THEME_COLORS[key];
  }
  return '#5B9BD5';
}

function byteToHexLower(n: number): string {
  const clamped = Number.isFinite(n) ? Math.max(0, Math.min(255, Math.floor(n))) : 0;
  return clamped.toString(16).padStart(2, '0');
}

function applyMsoTint(rgb: [number, number, number], tintPct: number): string {
  const clamped = Math.max(-100, Math.min(100, tintPct));
  const amount = clamped / 100;
  const [r, g, b] = rgb;
  if (amount >= 0) {
    return `#${byteToHexLower(r + (255 - r) * amount)}${byteToHexLower(g + (255 - g) * amount)}${byteToHexLower(b + (255 - b) * amount)}`;
  }
  const factor = 1 + amount;
  return `#${byteToHexLower(r * factor)}${byteToHexLower(g * factor)}${byteToHexLower(b * factor)}`;
}

function applyTintShade(
  rgb: [number, number, number],
  amount: number,
): string {
  const [r, g, b] = rgb;
  if (amount >= 0) {
    return formatColorHex(
      r + (255 - r) * amount,
      g + (255 - g) * amount,
      b + (255 - b) * amount,
    );
  }
  const factor = 1 + amount;
  return formatColorHex(r * factor, g * factor, b * factor);
}

const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];

const MONTH_ABBR = [
  'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
  'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec',
];

const DAY_NAMES = [
  'Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday',
];

const DAY_ABBR = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

function isDateFormat(fmt: string): boolean {
  const stripped = fmt.replace(/"[^"]*"/g, '');
  if (/[0#]/.test(stripped) && !/(?:yyyy|yy|MMMM|MMM|MM|dddd|ddd|dd|HH|hh|ss)/i.test(stripped)) {
    return false;
  }
  return /(?:yyyy|yy|MMMM|MMM|MM|dddd|ddd|dd|HH|hh|ss|AM\/PM|am\/pm)/.test(stripped)
    || (/(?:[yYdDmM].*[\/\-\:])|(?:[\/\-\:].*[yYdDmM])/.test(stripped) && !/[0#]/.test(stripped));
}

function formatDatePicture(serial: number, fmt: string): string {
  const d = visioSerialToDate(serial);
  const year = d.getUTCFullYear();
  const month = d.getUTCMonth(); // 0..11
  const day = d.getUTCDate();
  const weekday = d.getUTCDay();
  const hour24 = d.getUTCHours();
  const hour12 = hour24 % 12 === 0 ? 12 : hour24 % 12;
  const minute = d.getUTCMinutes();
  const second = d.getUTCSeconds();
  const hasAmPm = /AM\/PM|am\/pm|tt/i.test(fmt);

  // Tokenize quoted literals vs format tokens.
  const tokenRegex = /"[^"]*"|AM\/PM|am\/pm|yyyy|yy|MMMM|MMM|MM|M|dddd|ddd|dd|d|HH|H|hh|h|mm|m|ss|s|tt/g;
  const tokens: Array<{ raw: string; isLiteral: boolean; index: number }> = [];
  let lastIdx = 0;
  let match: RegExpExecArray | null;
  while ((match = tokenRegex.exec(fmt)) !== null) {
    if (match.index > lastIdx) {
      tokens.push({ raw: fmt.slice(lastIdx, match.index), isLiteral: true, index: lastIdx });
    }
    const raw = match[0];
    if (raw.startsWith('"') && raw.endsWith('"')) {
      tokens.push({ raw: raw.slice(1, -1), isLiteral: true, index: match.index });
    } else {
      tokens.push({ raw, isLiteral: false, index: match.index });
    }
    lastIdx = match.index + raw.length;
  }
  if (lastIdx < fmt.length) {
    tokens.push({ raw: fmt.slice(lastIdx), isLiteral: true, index: lastIdx });
  }

  const out: string[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (tok.isLiteral) {
      out.push(tok.raw);
      continue;
    }
    switch (tok.raw) {
      case 'yyyy':
        out.push(String(year).padStart(4, '0'));
        break;
      case 'yy':
        out.push(String(year % 100).padStart(2, '0'));
        break;
      case 'MMMM':
        out.push(MONTH_NAMES[month]);
        break;
      case 'MMM':
        out.push(MONTH_ABBR[month]);
        break;
      case 'MM':
        out.push(String(month + 1).padStart(2, '0'));
        break;
      case 'M':
        out.push(String(month + 1));
        break;
      case 'dddd':
        out.push(DAY_NAMES[weekday]);
        break;
      case 'ddd':
        out.push(DAY_ABBR[weekday]);
        break;
      case 'dd':
        out.push(String(day).padStart(2, '0'));
        break;
      case 'd':
        out.push(String(day));
        break;
      case 'HH':
        out.push(String(hour24).padStart(2, '0'));
        break;
      case 'H':
        out.push(String(hour24));
        break;
      case 'hh':
        out.push(String(hasAmPm ? hour12 : hour24).padStart(2, '0'));
        break;
      case 'h':
        out.push(String(hasAmPm ? hour12 : hour24));
        break;
      case 'mm':
      case 'm': {
        // Treat m/mm as minutes if preceded by H/h or followed by s.
        const prev = tokens.slice(0, i).reverse().find((t) => !t.isLiteral)?.raw;
        const next = tokens.slice(i + 1).find((t) => !t.isLiteral)?.raw;
        const isMinutes = prev === 'HH' || prev === 'H' || prev === 'hh' || prev === 'h'
          || next === 'ss' || next === 's';
        const v = isMinutes ? minute : month + 1;
        out.push(tok.raw.length === 2 ? String(v).padStart(2, '0') : String(v));
        break;
      }
      case 'ss':
        out.push(String(second).padStart(2, '0'));
        break;
      case 's':
        out.push(String(second));
        break;
      case 'AM/PM':
      case 'tt':
        out.push(hour24 < 12 ? 'AM' : 'PM');
        break;
      case 'am/pm':
        out.push(hour24 < 12 ? 'am' : 'pm');
        break;
      default:
        out.push(tok.raw);
        break;
    }
  }

  return out.join('');
}

function formatNumberPicture(num: number, fmt: string): string {
  const sections = fmt.split(';');
  let activeFmt = sections[0];
  let value = num;
  if (num < 0 && sections.length >= 2) {
    activeFmt = sections[1];
    value = Math.abs(num);
  } else if (num === 0 && sections.length >= 3) {
    activeFmt = sections[2];
  }

  const isNegative = num < 0 && sections.length < 2;
  const absVal = Math.abs(value);

  // Extract leading/trailing literal decorations (currency symbols, %, spaces, parens, quotes)
  const cleanFmt = activeFmt.replace(/"([^"]*)"/g, '$1');
  const firstPlaceholder = cleanFmt.search(/[0#.,]/);
  if (firstPlaceholder === -1) return cleanFmt;

  let lastPlaceholder = firstPlaceholder;
  for (let i = cleanFmt.length - 1; i >= firstPlaceholder; i--) {
    if (/[0#.,]/.test(cleanFmt[i])) {
      lastPlaceholder = i;
      break;
    }
  }

  const prefix = cleanFmt.slice(0, firstPlaceholder);
  const pattern = cleanFmt.slice(firstPlaceholder, lastPlaceholder + 1);
  const suffix = cleanFmt.slice(lastPlaceholder + 1);

  const isPercent = suffix.includes('%') || prefix.includes('%');
  const scaled = isPercent ? absVal * 100 : absVal;
  const useGrouping = pattern.includes(',');

  const dotIdx = pattern.indexOf('.');
  const intPattern = (dotIdx === -1 ? pattern : pattern.slice(0, dotIdx)).replace(/,/g, '');
  const fracPattern = dotIdx === -1 ? '' : pattern.slice(dotIdx + 1);

  const minIntDigits = (intPattern.match(/0/g) ?? []).length;
  const minFracDigits = (fracPattern.match(/0/g) ?? []).length;
  const maxFracDigits = fracPattern.replace(/[^0#]/g, '').length;

  const factor = 10 ** maxFracDigits;
  const rounded = Math.round(scaled * factor) / factor;
  const fixedStr = rounded.toFixed(maxFracDigits);
  let [intPart, fracPart = ''] = fixedStr.split('.');

  if (minIntDigits === 0 && intPart === '0' && fracPart.length > 0) {
    intPart = '';
  } else if (intPart.length < minIntDigits) {
    intPart = intPart.padStart(minIntDigits, '0');
  }

  if (useGrouping && intPart.length > 3) {
    intPart = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  }

  while (fracPart.length > minFracDigits && fracPart.endsWith('0')) {
    fracPart = fracPart.slice(0, -1);
  }

  const formattedBody = fracPart.length > 0 ? `${intPart}.${fracPart}` : intPart;
  const sign = isNegative && rounded !== 0 ? '-' : '';
  return `${sign}${prefix}${formattedBody}${suffix}`;
}

function roundHalfAwayFromZero(x: number, digits: number): number {
  const d = Math.trunc(digits);
  if (d >= 0) {
    const f = 10 ** d;
    const sign = x < 0 ? -1 : 1;
    return (sign * Math.round(Math.abs(x) * f)) / f;
  }
  const f = 10 ** -d;
  const sign = x < 0 ? -1 : 1;
  return sign * Math.round(Math.abs(x) / f) * f;
}

// ---------------------------------------------------------------------------
// Built-in Function Implementations
// ---------------------------------------------------------------------------

const BUILTINS: Record<string, BuiltinFnImpl> = {
  // ---- Control / Logic ----
  IF: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const cond = args[0];
    if (cond.kind === 'error') return cond;
    if (asBoolean(cond)) {
      return args[1];
    }
    return args.length >= 3 ? args[2] : boolVal(false);
  },

  AND: (args) => {
    if (args.length === 0) return errVal('#VALUE!');
    const err = firstError(args);
    if (err) return err;
    for (const arg of args) {
      if (!asBoolean(arg)) return boolVal(false);
    }
    return boolVal(true);
  },

  OR: (args) => {
    if (args.length === 0) return errVal('#VALUE!');
    const err = firstError(args);
    if (err) return err;
    for (const arg of args) {
      if (asBoolean(arg)) return boolVal(true);
    }
    return boolVal(false);
  },

  NOT: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    return boolVal(!asBoolean(args[0]));
  },

  GUARD: (args) => {
    return args.length >= 1 ? args[0] : emptyVal();
  },

  THEMEGUARD: (args) => {
    return args.length >= 1 ? args[0] : emptyVal();
  },

  SETATREF: (args) => {
    if (args.length >= 3 && asBoolean(args[2])) {
      return numVal(0);
    }
    return args.length >= 1 ? args[0] : emptyVal();
  },

  SETATREFEXPR: (args) => {
    return args.length >= 1 ? args[0] : numVal(0);
  },

  SETATREFEVAL: (args) => {
    return args.length >= 1 ? args[0] : numVal(0);
  },

  SETF: () => numVal(0),

  GETREF: (args) => {
    return args.length >= 1 ? args[0] : numVal(0);
  },

  REF: (args) => {
    return args.length >= 1 ? args[0] : boolVal(false);
  },

  OPENTEXTWIN: () => numVal(0),

  _XFTRIGGER: () => numVal(0),

  DEFAULTEVENT: () => numVal(0),

  DEPENDSON: () => numVal(0),

  ISERR: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    return boolVal(args[0].kind === 'error' && args[0].code !== '#N/A');
  },

  ISERRNA: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    return boolVal(args[0].kind === 'error' && args[0].code === '#N/A');
  },

  ISERROR: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    return boolVal(args[0].kind === 'error');
  },

  NOFORMULA: () => emptyVal(),

  // ---- Math / Trig ----
  ABS: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal(Math.abs(n), unitOf(args[0]));
  },

  SIGN: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal(n > 0 ? 1 : n < 0 ? -1 : 0);
  },

  MIN: (args) => {
    if (args.length === 0) return errVal('#VALUE!');
    let best = Infinity;
    for (const arg of args) {
      const n = requireNum(arg);
      if (isErr(n)) return n;
      if (n < best) best = n;
    }
    return numVal(best, unitOf(args[0]));
  },

  MAX: (args) => {
    if (args.length === 0) return errVal('#VALUE!');
    let best = -Infinity;
    for (const arg of args) {
      const n = requireNum(arg);
      if (isErr(n)) return n;
      if (n > best) best = n;
    }
    return numVal(best, unitOf(args[0]));
  },

  SUM: (args) => {
    let total = 0;
    for (const arg of args) {
      const n = requireNum(arg);
      if (isErr(n)) return n;
      total += n;
    }
    return numVal(total, args.length > 0 ? unitOf(args[0]) : undefined);
  },

  BOUND: (args) => {
    if (args.length < 4 || args.length % 2 !== 0) return errVal('#VALUE!');
    const err = firstError(args);
    if (err) return err;
    const val = requireNum(args[0]);
    if (isErr(val)) return val;
    const type = requireNum(args[1]);
    if (isErr(type)) return type;
    if (type !== 0 && type !== 1) return errVal('#VALUE!');

    const unit = unitOf(args[0]);
    if (type === 0) {
      // Include / clamp to the nearest allowed interval.
      let best = val;
      let bestDist = Infinity;
      for (let i = 2; i < args.length; i += 2) {
        const b1 = requireNum(args[i]);
        if (isErr(b1)) return b1;
        const b2 = requireNum(args[i + 1]);
        if (isErr(b2)) return b2;
        const lo = Math.min(b1, b2);
        const hi = Math.max(b1, b2);
        if (val >= lo && val <= hi) return numVal(val, unit);
        const clamped = val < lo ? lo : hi;
        const dist = Math.abs(val - clamped);
        if (dist < bestDist) {
          bestDist = dist;
          best = clamped;
        }
      }
      return numVal(best, unit);
    }

    // type === 1: exclude — push out of any forbidden interval to the nearest bound.
    let current = val;
    for (let i = 2; i < args.length; i += 2) {
      const b1 = requireNum(args[i]);
      if (isErr(b1)) return b1;
      const b2 = requireNum(args[i + 1]);
      if (isErr(b2)) return b2;
      const lo = Math.min(b1, b2);
      const hi = Math.max(b1, b2);
      if (current > lo && current < hi) {
        current = current - lo <= hi - current ? lo : hi;
      }
    }
    return numVal(current, unit);
  },

  INT: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal(Math.floor(n));
  },

  TRUNC: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    const digits = args.length >= 2 ? requireNum(args[1]) : 0;
    if (isErr(digits)) return digits;
    const d = Math.trunc(digits);
    if (d === 0) return numVal(Math.trunc(n));
    const factor = 10 ** d;
    if (!Number.isFinite(factor)) return numVal(d > 0 ? n : 0);
    return numVal(Math.trunc(n * factor) / factor);
  },

  ROUND: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    const digits = args.length >= 2 ? requireNum(args[1]) : 0;
    if (isErr(digits)) return digits;
    const res = roundHalfAwayFromZero(n, digits);
    return Number.isFinite(res) ? numVal(res) : errVal('#NUM!');
  },

  FLOOR: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    const mult = args.length >= 2 ? requireNum(args[1]) : 1;
    if (isErr(mult)) return mult;
    if (mult === 0) return errVal('#DIV/0!');
    return numVal(Math.floor(n / mult) * mult, unitOf(args[0]));
  },

  CEILING: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    const mult = args.length >= 2 ? requireNum(args[1]) : 1;
    if (isErr(mult)) return mult;
    if (mult === 0) return errVal('#DIV/0!');
    return numVal(Math.ceil(n / mult) * mult, unitOf(args[0]));
  },

  SQRT: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    if (n < 0) return errVal('#NUM!');
    return numVal(Math.sqrt(n));
  },

  POW: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const base = requireNum(args[0]);
    if (isErr(base)) return base;
    const exp = requireNum(args[1]);
    if (isErr(exp)) return exp;
    if (base === 0 && exp < 0) return errVal('#DIV/0!');
    const res = Math.pow(base, exp);
    return Number.isFinite(res) ? numVal(res) : errVal('#NUM!');
  },

  EXP: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    const res = Math.exp(n);
    return Number.isFinite(res) ? numVal(res) : errVal('#NUM!');
  },

  LN: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    if (n <= 0) return errVal('#NUM!');
    return numVal(Math.log(n));
  },

  LOG10: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    if (n <= 0) return errVal('#NUM!');
    return numVal(Math.log10(n));
  },

  MODULUS: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    const d = requireNum(args[1]);
    if (isErr(d)) return d;
    if (d === 0) return errVal('#DIV/0!');
    return numVal(n - d * Math.floor(n / d));
  },

  PI: () => numVal(Math.PI),

  SIN: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal(Math.sin(n));
  },

  COS: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal(Math.cos(n));
  },

  TAN: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal(Math.tan(n));
  },

  ASIN: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    if (n < -1 || n > 1) return errVal('#NUM!');
    return numVal(Math.asin(n), 'RAD');
  },

  ACOS: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    if (n < -1 || n > 1) return errVal('#NUM!');
    return numVal(Math.acos(n), 'RAD');
  },

  ATAN: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal(Math.atan(n), 'RAD');
  },

  ATAN2: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const y = requireNum(args[0]);
    if (isErr(y)) return y;
    const x = requireNum(args[1]);
    if (isErr(x)) return x;
    if (y === 0 && x === 0) return numVal(0, 'RAD');
    return numVal(Math.atan2(y, x), 'RAD');
  },

  RAD: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal((n * Math.PI) / 180, 'RAD');
  },

  DEG: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal((n * 180) / Math.PI, 'DEG');
  },

  ANG360: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    const twoPi = 2 * Math.PI;
    let r = n % twoPi;
    if (r < 0) r += twoPi;
    if (r >= twoPi) r = 0;
    return numVal(r, 'RAD');
  },

  HYPOT: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const x = requireNum(args[0]);
    if (isErr(x)) return x;
    const y = requireNum(args[1]);
    if (isErr(y)) return y;
    return numVal(Math.hypot(x, y), unitOf(args[0]) ?? unitOf(args[1]));
  },

  MAGNITUDE: (args) => {
    if (args.length === 2) {
      const dx = requireNum(args[0]);
      if (isErr(dx)) return dx;
      const dy = requireNum(args[1]);
      if (isErr(dy)) return dy;
      return numVal(Math.hypot(dx, dy), unitOf(args[0]) ?? unitOf(args[1]));
    }
    if (args.length < 4) return errVal('#VALUE!');
    const dx1 = requireNum(args[0]);
    if (isErr(dx1)) return dx1;
    const dy1 = requireNum(args[1]);
    if (isErr(dy1)) return dy1;
    const dx2 = requireNum(args[2]);
    if (isErr(dx2)) return dx2;
    const dy2 = requireNum(args[3]);
    if (isErr(dy2)) return dy2;
    return numVal(Math.hypot(dx2 - dx1, dy2 - dy1), unitOf(args[0]) ?? unitOf(args[2]));
  },

  // ---- String / List ----
  LEN: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    return numVal(asString(args[0]).length);
  },

  LEFT: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    const s = asString(args[0]);
    const n = args.length >= 2 ? requireNum(args[1]) : 1;
    if (isErr(n)) return n;
    if (n < 0) return errVal('#VALUE!');
    return strVal(s.slice(0, Math.floor(n)));
  },

  RIGHT: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    const s = asString(args[0]);
    const n = args.length >= 2 ? requireNum(args[1]) : 1;
    if (isErr(n)) return n;
    if (n < 0) return errVal('#VALUE!');
    const count = Math.floor(n);
    return strVal(count === 0 ? '' : s.slice(-count));
  },

  MID: (args) => {
    if (args.length < 3) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 3));
    if (err) return err;
    const s = asString(args[0]);
    const start1 = requireNum(args[1]);
    if (isErr(start1)) return start1;
    const len = requireNum(args[2]);
    if (isErr(len)) return len;
    if (start1 < 1 || len < 0) return errVal('#VALUE!');
    const startIdx = Math.floor(start1) - 1;
    return strVal(s.slice(startIdx, startIdx + Math.floor(len)));
  },

  UPPER: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    return strVal(asString(args[0]).toUpperCase());
  },

  LOWER: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    return strVal(asString(args[0]).toLowerCase());
  },

  TRIM: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    return strVal(asString(args[0]).trim().replace(/\s+/g, ' '));
  },

  FIND: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 3));
    if (err) return err;
    const needle = asString(args[0]);
    const haystack = asString(args[1]);
    const start1 = args.length >= 3 ? requireNum(args[2]) : 1;
    if (isErr(start1)) return start1;
    const startIdx = Math.floor(start1) - 1;
    if (startIdx < 0 || startIdx > haystack.length) return errVal('#VALUE!');
    const found = haystack.indexOf(needle, startIdx);
    return found === -1 ? errVal('#VALUE!') : numVal(found + 1);
  },

  SUBSTITUTE: (args) => {
    if (args.length < 3) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 4));
    if (err) return err;
    const text = asString(args[0]);
    const oldStr = asString(args[1]);
    const newStr = asString(args[2]);
    if (oldStr === '') return strVal(text);

    if (args.length < 4 || args[3].kind === 'empty') {
      return strVal(text.split(oldStr).join(newStr));
    }

    const instance = requireNum(args[3]);
    if (isErr(instance)) return instance;
    const target = Math.floor(instance);
    if (target < 1) return errVal('#VALUE!');

    let count = 0;
    let searchFrom = 0;
    while (searchFrom <= text.length) {
      const idx = text.indexOf(oldStr, searchFrom);
      if (idx === -1) break;
      count += 1;
      if (count === target) {
        return strVal(text.slice(0, idx) + newStr + text.slice(idx + oldStr.length));
      }
      searchFrom = idx + oldStr.length;
    }
    return strVal(text);
  },

  STRSAME: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 3));
    if (err) return err;
    const a = asString(args[0]);
    const b = asString(args[1]);
    const ignoreCase = args.length >= 3 ? asBoolean(args[2]) : false;
    return boolVal(ignoreCase ? a.toLowerCase() === b.toLowerCase() : a === b);
  },

  STRSAMEEX: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 4));
    if (err) return err;
    let a = asString(args[0]);
    let b = asString(args[1]);
    let ignoreCase = false;
    let ignoreNonspace = false;

    if (args.length === 3) {
      ignoreCase = asBoolean(args[2]);
    } else if (args.length >= 4) {
      const flagVal = requireNum(args[3]);
      if (isErr(flagVal)) return flagVal;
      const flags = Math.trunc(flagVal);
      ignoreCase = (flags & 1) !== 0 || (flags & 32) !== 0;
      ignoreNonspace = (flags & 4) !== 0;
    }

    if (ignoreNonspace) {
      a = a.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
      b = b.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    }
    if (ignoreCase) {
      a = a.toLowerCase();
      b = b.toLowerCase();
    }
    return boolVal(a === b);
  },

  INDEX: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 3));
    if (err) return err;
    const idxVal = requireNum(args[0]);
    if (isErr(idxVal)) return idxVal;
    const list = asString(args[1]);
    const delim = args.length >= 3 ? asString(args[2]) : ';';
    const fallback = args.length >= 4 ? args[3] : strVal('');
    const idx = Math.floor(idxVal);
    if (list === '') return idx === 0 ? strVal('') : fallback;
    const items = delim === '' ? [list] : list.split(delim);
    if (idx < 0 || idx >= items.length) return fallback;
    return strVal(items[idx]);
  },

  LOOKUP: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 3));
    if (err) return err;
    const key = asString(args[0]).toLowerCase();
    const list = asString(args[1]);
    const delim = args.length >= 3 ? asString(args[2]) : ';';
    if (list === '') return numVal(-1);
    const items = delim === '' ? [list] : list.split(delim);
    for (let i = 0; i < items.length; i++) {
      if (items[i].toLowerCase() === key) return numVal(i);
    }
    return numVal(-1);
  },

  LISTMEMBERCOUNT: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    const list = asString(args[0]);
    const delim = args.length >= 2 ? asString(args[1]) : ';';
    if (list === '') return numVal(0);
    if (delim === '') return numVal(1);
    return numVal(list.split(delim).length);
  },

  FORMAT: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    const val = args[0];
    const fmt = asString(args[1]);
    if (fmt === '' || fmt === '@') return strVal(asString(val));

    if (val.kind === 'number') {
      if (isDateFormat(fmt)) {
        return strVal(formatDatePicture(val.value, fmt));
      }
      return strVal(formatNumberPicture(val.value, fmt));
    }

    if (val.kind === 'string') {
      const numeric = asNumber(val);
      if (numeric !== null && val.value.trim() !== '') {
        if (isDateFormat(fmt)) {
          return strVal(formatDatePicture(numeric, fmt));
        }
        return strVal(formatNumberPicture(numeric, fmt));
      }
      return strVal(val.value);
    }

    if (val.kind === 'boolean') {
      return strVal(val.value ? 'TRUE' : 'FALSE');
    }

    return strVal(asString(val));
  },

  CHAR: (args) => {
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    const code = Math.floor(n);
    if (code < 0 || code > 0x10ffff) return errVal('#VALUE!');
    return strVal(String.fromCodePoint(code));
  },

  CONCAT: (args) => {
    const err = firstError(args);
    if (err) return err;
    return strVal(args.map(asString).join(''));
  },

  // ---- Color / Theme ----
  RGB: (args) => {
    if (args.length < 3) return errVal('#VALUE!');
    const r = requireNum(args[0]);
    if (isErr(r)) return r;
    const g = requireNum(args[1]);
    if (isErr(g)) return g;
    const b = requireNum(args[2]);
    if (isErr(b)) return b;
    return strVal(formatColorHex(r, g, b));
  },

  RGBA: (args) => {
    if (args.length < 4) return errVal('#VALUE!');
    const r = requireNum(args[0]);
    if (isErr(r)) return r;
    const g = requireNum(args[1]);
    if (isErr(g)) return g;
    const b = requireNum(args[2]);
    if (isErr(b)) return b;
    const a = requireNum(args[3]);
    if (isErr(a)) return a;
    const rr = clampByte(r);
    const gg = clampByte(g);
    const bb = clampByte(b);
    const aa = clampByte(a);
    if (aa === 255) return strVal(formatColorHex(rr, gg, bb));
    const alpha = aa === 0 ? 0 : Number((aa / 255).toFixed(3));
    return strVal(`rgba(${rr}, ${gg}, ${bb}, ${alpha})`);
  },

  HSL: (args) => {
    if (args.length < 3) return errVal('#VALUE!');
    const h = requireNum(args[0]);
    if (isErr(h)) return h;
    const s = requireNum(args[1]);
    if (isErr(s)) return s;
    const l = requireNum(args[2]);
    if (isErr(l)) return l;
    const [r, g, b] = visioHslToRgb(h, s, l);
    return strVal(formatColorHex(r, g, b));
  },

  THEMEVAL: (args, ctx) => {
    if (args.length < 1) {
      const cached = ctx?.getCurrentCellCachedValue?.();
      return cached !== undefined ? cached : strVal('Themed');
    }
    if (args[0].kind === 'error') return args[0];
    const key = asString(args[0]);
    const resolved = ctx?.themeVal?.(key);
    if (resolved !== undefined) return resolved;
    if (args.length >= 2) return args[1];
    const cached = ctx?.getCurrentCellCachedValue?.();
    return cached !== undefined ? cached : emptyVal();
  },

  THEME: (args, ctx) => {
    if (args.length < 1) return strVal('#5b9bd5');
    if (args[0].kind === 'error') return args[0];
    const resolved = resolveThemeColor(asString(args[0]), ctx);
    return strVal(resolved.toLowerCase());
  },

  MSOTINT: (args, ctx) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    let rgb = parseColorRgb(args[0]);
    if (!rgb && args[0].kind === 'string') {
      const fallbackHex = resolveThemeColor(args[0].value, ctx);
      rgb = parseColorRgb(strVal(fallbackHex));
    }
    if (!rgb) {
      const cached = ctx?.getCurrentCellCachedValue?.();
      if (cached) return cached;
      return errVal('#VALUE!');
    }
    const tint = requireNum(args[1]);
    if (isErr(tint)) return tint;
    return strVal(applyMsoTint(rgb, tint));
  },

  MSOSHADE: (args, ctx) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    let rgb = parseColorRgb(args[0]);
    if (!rgb && args[0].kind === 'string') {
      const fallbackHex = resolveThemeColor(args[0].value, ctx);
      rgb = parseColorRgb(strVal(fallbackHex));
    }
    if (!rgb) {
      const cached = ctx?.getCurrentCellCachedValue?.();
      if (cached) return cached;
      return errVal('#VALUE!');
    }
    const shade = requireNum(args[1]);
    if (isErr(shade)) return shade;
    return strVal(applyMsoTint(rgb, -Math.abs(shade)));
  },

  LUMDIFF: (args) => {
    if (args.length < 2) return numVal(0);
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    const rgb1 = parseColorRgb(args[0]);
    const rgb2 = parseColorRgb(args[1]);
    if (!rgb1 || !rgb2) return numVal(0);
    const l1 = rgbToVisioHsl(rgb1[0], rgb1[1], rgb1[2])[2];
    const l2 = rgbToVisioHsl(rgb2[0], rgb2[1], rgb2[2])[2];
    return numVal(l1 - l2);
  },

  TINT: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    const rgb = parseColorRgb(args[0]);
    if (!rgb) return errVal('#VALUE!');
    const amt = requireNum(args[1]);
    if (isErr(amt)) return amt;
    return strVal(applyTintShade(rgb, normalizeColorDelta(amt)));
  },

  SHADE: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 2));
    if (err) return err;
    const rgb = parseColorRgb(args[0]);
    if (!rgb) return errVal('#VALUE!');
    const amt = requireNum(args[1]);
    if (isErr(amt)) return amt;
    return strVal(applyTintShade(rgb, -normalizeColorDelta(amt)));
  },

  RED: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    const rgb = parseColorRgb(args[0]);
    return rgb ? numVal(rgb[0]) : errVal('#VALUE!');
  },

  GREEN: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    const rgb = parseColorRgb(args[0]);
    return rgb ? numVal(rgb[1]) : errVal('#VALUE!');
  },

  BLUE: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    const rgb = parseColorRgb(args[0]);
    return rgb ? numVal(rgb[2]) : errVal('#VALUE!');
  },

  HUE: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    const rgb = parseColorRgb(args[0]);
    return rgb ? numVal(rgbToVisioHsl(rgb[0], rgb[1], rgb[2])[0]) : errVal('#VALUE!');
  },

  SAT: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    const rgb = parseColorRgb(args[0]);
    return rgb ? numVal(rgbToVisioHsl(rgb[0], rgb[1], rgb[2])[1]) : errVal('#VALUE!');
  },

  LUM: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    const rgb = parseColorRgb(args[0]);
    return rgb ? numVal(rgbToVisioHsl(rgb[0], rgb[1], rgb[2])[2]) : errVal('#VALUE!');
  },

  // ---- Coordinate / Glue ----
  PNT: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const x = requireNum(args[0]);
    if (isErr(x)) return x;
    const y = requireNum(args[1]);
    if (isErr(y)) return y;
    return pntVal(x, y, unitOf(args[0]) ?? unitOf(args[1]));
  },

  PNTX: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    if (args[0].kind !== 'point') return errVal('#VALUE!');
    return numVal(args[0].x, args[0].unit);
  },

  PNTY: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    if (args[0].kind !== 'point') return errVal('#VALUE!');
    return numVal(args[0].y, args[0].unit);
  },

  PAR: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    if (args[0].kind !== 'point') return errVal('#VALUE!');
    return args[0];
  },

  LOC: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    if (args[0].kind !== 'point') return errVal('#VALUE!');
    return args[0];
  },

  LOCTOPAR: (args, ctx) => {
    if (args.length < 1) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 3));
    if (err) return err;
    const p = args[0];
    if (p.kind !== 'point') return errVal('#VALUE!');
    const src = args.length >= 2 ? asString(args[1]) : '';
    const dst = args.length >= 3 ? asString(args[2]) : '';
    const transformed = ctx?.transformPoint?.(p.x, p.y, src, dst, 'loctopar');
    if (transformed) return pntVal(transformed.x, transformed.y, p.unit);
    return p;
  },

  PARTOLOC: (args, ctx) => {
    if (args.length < 1) return errVal('#VALUE!');
    const err = firstError(args.slice(0, 3));
    if (err) return err;
    const p = args[0];
    if (p.kind !== 'point') return errVal('#VALUE!');
    const src = args.length >= 2 ? asString(args[1]) : '';
    const dst = args.length >= 3 ? asString(args[2]) : '';
    const transformed = ctx?.transformPoint?.(p.x, p.y, src, dst, 'partoloc');
    if (transformed) return pntVal(transformed.x, transformed.y, p.unit);
    return p;
  },

  WALKGLUE: (args) => {
    const err = firstError(args);
    if (err) return err;
    return numVal(0);
  },

  GRAVITY: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    const val = requireNum(args[0]);
    if (isErr(val)) return val;
    const b1 = args.length >= 2 ? requireNum(args[1]) : -Math.PI / 3;
    if (isErr(b1)) return b1;
    const b2 = args.length >= 3 ? requireNum(args[2]) : (2 * Math.PI) / 3;
    if (isErr(b2)) return b2;
    // Visio GRAVITY(angle, angle1, angle2) returns 0 when angle is within [min, max]
    // (normalized to (-pi, pi]), or pi (180 deg) when outside to keep text upright.
    const twoPi = Math.PI * 2;
    let norm = (((val + Math.PI) % twoPi) + twoPi) % twoPi - Math.PI;
    if (norm <= -Math.PI) norm += twoPi;
    const lo = Math.min(b1, b2);
    const hi = Math.max(b1, b2);
    return numVal(norm >= lo && norm <= hi ? 0 : Math.PI, 'RAD');
  },

  RUNADDON: (args) => {
    const err = firstError(args);
    if (err) return err;
    return numVal(0);
  },

  RUNADDONWARGS: () => numVal(0),
  RUNMACRO: () => numVal(0),
  DOCMD: () => numVal(0),
  DOOLEVERB: () => numVal(0),
  CALLTHIS: () => numVal(0),
  QUEUEMARKEREVENT: () => numVal(0),
  GOTOPAGE: () => numVal(0),
  HYPERLINK: () => numVal(0),
  OPENFILE: () => numVal(0),
  PLAYSOUND: () => numVal(0),
  _WALKGLUE: () => numVal(0),

  // ---- Bitwise ----
  BITXOR: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const a = requireNum(args[0]);
    if (isErr(a)) return a;
    const b = requireNum(args[1]);
    if (isErr(b)) return b;
    return numVal(Math.trunc(a) ^ Math.trunc(b));
  },

  BITAND: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const a = requireNum(args[0]);
    if (isErr(a)) return a;
    const b = requireNum(args[1]);
    if (isErr(b)) return b;
    return numVal(Math.trunc(a) & Math.trunc(b));
  },

  BITOR: (args) => {
    if (args.length < 2) return errVal('#VALUE!');
    const a = requireNum(args[0]);
    if (isErr(a)) return a;
    const b = requireNum(args[1]);
    if (isErr(b)) return b;
    return numVal(Math.trunc(a) | Math.trunc(b));
  },

  BITNOT: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    const a = requireNum(args[0]);
    if (isErr(a)) return a;
    return numVal(~Math.trunc(a));
  },

  // ---- Field / Text Measurement / Document Metadata ----
  FIELDPICTURE: (args) => {
    const code = args.length >= 1 ? requireNum(args[0]) : 0;
    if (isErr(code)) return code;
    return strVal(`esc(${Math.trunc(code)})`);
  },

  SHAPETEXT: (args, ctx) => {
    if (args.length >= 1) {
      if (args[0].kind === 'error') return args[0];
      return strVal(asString(args[0]));
    }
    return strVal(ctx?.getShapeText?.() ?? '');
  },

  TEXTWIDTH: (args) => {
    if (args.length < 1) return numVal(0, 'IN');
    if (args[0].kind === 'error') return args[0];
    const text = asString(args[0]);
    if (text === '') return numVal(0, 'IN');
    const lines = text.split(/\r?\n/);
    const maxLen = lines.reduce((acc, line) => Math.max(acc, line.length), 0);
    const estWidth = maxLen * 0.075;
    if (args.length >= 2) {
      const maxWidth = asNumber(args[1]);
      if (maxWidth !== null && maxWidth > 0) {
        return numVal(Math.min(estWidth, maxWidth), 'IN');
      }
    }
    return numVal(estWidth, 'IN');
  },

  TEXTHEIGHT: (args) => {
    if (args.length < 1) return numVal(0, 'IN');
    if (args[0].kind === 'error') return args[0];
    const text = asString(args[0]);
    if (text === '') return numVal(0, 'IN');
    const maxWidth = args.length >= 2 ? asNumber(args[1]) : null;
    const rawLines = text.split(/\r?\n/);
    let totalLines = 0;
    const charsPerLine = maxWidth !== null && maxWidth > 0 ? Math.max(1, Math.floor(maxWidth / 0.075)) : Infinity;
    for (const line of rawLines) {
      if (line.length === 0) {
        totalLines += 1;
      } else if (Number.isFinite(charsPerLine)) {
        totalLines += Math.ceil(line.length / charsPerLine);
      } else {
        totalLines += 1;
      }
    }
    return numVal(totalLines * 0.18, 'IN');
  },

  CATEGORY: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.category ?? ''),
  TITLE: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.title ?? ''),
  SUBJECT: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.subject ?? ''),
  CREATOR: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.creator ?? ''),
  COMPANY: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.company ?? ''),
  MANAGER: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.manager ?? ''),
  KEYWORDS: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.keywords ?? ''),
  DESCRIPTION: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.description ?? ''),
  DOCNAME: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.fileName ?? ''),
  FILENAME: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.fileName ?? ''),
  DIRECTORY: () => strVal(''),
  PAGENUMBER: (_args, ctx) => numVal(ctx?.getPageInfo?.()?.pageNumber ?? 1),
  PAGECOUNT: (_args, ctx) => numVal(ctx?.getPageInfo?.()?.pageCount ?? 1),
  PAGENAME: (_args, ctx) => strVal(ctx?.getPageInfo?.()?.pageName ?? ''),
  DOCLASTEDIT: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.modifiedAt ?? ''),
  DOCLASTSAVE: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.modifiedAt ?? ''),
  DOCLASTPRINT: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.lastPrintedAt ?? ''),
  DOCCREATION: (_args, ctx) => strVal(ctx?.getDocMeta?.()?.createdAt ?? ''),
  MASTERNAME: (_args, ctx) => strVal(ctx?.getMasterName?.() ?? ''),

  // ---- Date / Time ----
  NOW: (_args, ctx) => {
    const now = ctx?.now ? ctx.now() : new Date();
    return numVal(dateToVisioSerial(now), 'DATE');
  },

  DATE: (args) => {
    if (args.length < 3) return errVal('#VALUE!');
    const y = requireNum(args[0]);
    if (isErr(y)) return y;
    const m = requireNum(args[1]);
    if (isErr(m)) return m;
    const d = requireNum(args[2]);
    if (isErr(d)) return d;
    const date = new Date(0);
    date.setUTCFullYear(Math.trunc(y), Math.trunc(m) - 1, Math.trunc(d));
    date.setUTCHours(0, 0, 0, 0);
    if (Number.isNaN(date.getTime())) return errVal('#VALUE!');
    return numVal(dateToVisioSerial(date), 'DATE');
  },

  DATETIME: (args) => {
    if (args.length < 1) return errVal('#VALUE!');
    if (args[0].kind === 'error') return args[0];
    if (args[0].kind === 'string') {
      const parsed = parseMeasurement(args[0].value, 'DATE');
      if (Number.isFinite(parsed.value) && parsed.unit === 'DATE') {
        return numVal(parsed.value, 'DATE');
      }
      const num = asNumber(args[0]);
      return num === null ? errVal('#VALUE!') : numVal(num, 'DATE');
    }
    const n = requireNum(args[0]);
    if (isErr(n)) return n;
    return numVal(n, 'DATE');
  },

  YEAR: (args) => {
    const serial = requireNum(args[0]);
    if (isErr(serial)) return serial;
    const d = visioSerialToDate(serial);
    if (Number.isNaN(d.getTime())) return errVal('#VALUE!');
    return numVal(d.getUTCFullYear());
  },

  MONTH: (args) => {
    const serial = requireNum(args[0]);
    if (isErr(serial)) return serial;
    const d = visioSerialToDate(serial);
    if (Number.isNaN(d.getTime())) return errVal('#VALUE!');
    return numVal(d.getUTCMonth() + 1);
  },

  DAY: (args) => {
    const serial = requireNum(args[0]);
    if (isErr(serial)) return serial;
    const d = visioSerialToDate(serial);
    if (Number.isNaN(d.getTime())) return errVal('#VALUE!');
    return numVal(d.getUTCDate());
  },
};

export const BUILTIN_FUNCTION_NAMES: readonly string[] = Object.freeze(
  Object.keys(BUILTINS),
);

export function isBuiltinFunction(name: string): boolean {
  return Object.prototype.hasOwnProperty.call(BUILTINS, name.toUpperCase());
}

export function evaluateBuiltinFunction(
  name: string,
  args: FormulaValue[],
  ctx?: FunctionEvalContext,
): FormulaValue {
  const key = name.toUpperCase();
  if (!Object.prototype.hasOwnProperty.call(BUILTINS, key)) {
    return errVal('#NAME?');
  }
  return BUILTINS[key](args, ctx);
}
