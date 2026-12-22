import { normalizeUnit, parseMeasurement, toInternalUnit } from '@/core/units/units';
import type { VisioUnit } from '@/types/visio';

/** Error thrown when a Visio ShapeSheet formula cannot be tokenized or parsed. */
export class FormulaSyntaxError extends Error {
  public readonly position: number;
  public readonly input: string;

  constructor(message: string, position: number, input: string) {
    super(`${message} (at position ${position})`);
    this.name = 'FormulaSyntaxError';
    this.position = position;
    this.input = input;
  }
}

export type TokenType = 'number' | 'string' | 'ident' | 'operator' | 'punct' | 'eof';

export interface Token {
  type: TokenType;
  value: string;
  start: number;
  end: number;
  /** Numeric value in the written unit (for `F.I`, total inches). */
  rawValue?: number;
  /** Numeric value converted into Visio internal base units (IN / RAD / fraction / days / scalar). */
  numericValue?: number;
  /** Canonical Visio unit code when a unit suffix was attached. */
  unit?: VisioUnit;
}

export type UnaryOp = '+' | '-' | 'NOT';

export type BinaryOp =
  | '+'
  | '-'
  | '*'
  | '/'
  | '^'
  | '&'
  | '='
  | '<>'
  | '<'
  | '<='
  | '>'
  | '>=';

export interface NumberNode {
  kind: 'number';
  value: number;
  rawValue: number;
  unit?: VisioUnit;
  raw: string;
}

export interface StringNode {
  kind: 'string';
  value: string;
}

export interface BooleanNode {
  kind: 'boolean';
  value: boolean;
}

export interface EmptyNode {
  kind: 'empty';
}

export interface CellRefNode {
  kind: 'cellRef';
  sheet?: string;
  pageName?: string;
  cell: string;
  raw: string;
}

export interface UnaryNode {
  kind: 'unary';
  op: UnaryOp;
  operand: AstNode;
}

export interface BinaryNode {
  kind: 'binary';
  op: BinaryOp;
  left: AstNode;
  right: AstNode;
}

export interface CallNode {
  kind: 'call';
  name: string;
  args: AstNode[];
}

export type AstNode =
  | NumberNode
  | StringNode
  | BooleanNode
  | EmptyNode
  | CellRefNode
  | UnaryNode
  | BinaryNode
  | CallNode;

const SINGLE_CHAR_OPERATORS = new Set(['+', '-', '*', '/', '^', '&', '=', '<', '>', '!', '.']);
const PUNCT_CHARS = new Set(['(', ')', ',', '[', ']']);
const DOTTED_UNIT_CODES = new Set(['f.i.', 'f.i', 'e.w', 'e.d', 'e.h', 'e.m', 'e.s']);

const COMPOUND_FEET_INCHES_RE =
  /^[ \t]*(?:'|ft\.?)[ \t]*(\d+(?:\.\d+)?(?:[ \t]+\d+[ \t]*\/[ \t]*\d+)?|\d+[ \t]*\/[ \t]*\d+)[ \t]*(?:"|in\.?)/i;

function isDigit(ch: string): boolean {
  return ch >= '0' && ch <= '9';
}

function isIdentStart(ch: string): boolean {
  return (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z') || ch === '_';
}

function isIdentPart(ch: string): boolean {
  return isIdentStart(ch) || isDigit(ch);
}

function isAsciiLetter(ch: string): boolean {
  return (ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z');
}

function isHorizontalSpace(ch: string): boolean {
  return ch === ' ' || ch === '\t';
}

function isWhitespace(ch: string): boolean {
  return ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n';
}

/**
 * Attempt to read a Visio unit suffix immediately after a numeric literal.
 * Never consumes trailing whitespace or unrelated operator/identifier words.
 */
function matchUnitSuffix(
  input: string,
  afterNumPos: number,
): { end: number; unit: VisioUnit; isCompoundFeetInches: boolean } | null {
  const len = input.length;
  let pos = afterNumPos;
  while (pos < len && isHorizontalSpace(input[pos])) {
    pos += 1;
  }
  if (pos >= len) return null;

  // 1. Compound feet & inches: e.g. 3' 6", 3'6", 3' 6 1/2", 3 ft 6 in, 3 ft. 6 in.
  const rest = input.slice(pos);
  const fiMatch = COMPOUND_FEET_INCHES_RE.exec(rest);
  if (fiMatch) {
    const end = pos + fiMatch[0].length;
    const afterChar = end < len ? input[end] : '';
    if (!afterChar || !isIdentPart(afterChar)) {
      return { end, unit: 'F.I', isCompoundFeetInches: true };
    }
  }

  // 2. Single-character unit symbols: %, °, ', "
  const ch = input[pos];
  if (ch === '%' || ch === '°' || ch === "'" || ch === '"') {
    const unit = normalizeUnit(ch);
    if (unit) {
      return { end: pos + 1, unit, isCompoundFeetInches: false };
    }
  }

  // 3. Explicit dotted unit codes: f.i., f.i, e.w, e.d, e.h, e.m, e.s
  for (const code of DOTTED_UNIT_CODES) {
    if (rest.slice(0, code.length).toLowerCase() === code) {
      const end = pos + code.length;
      const afterChar = end < len ? input[end] : '';
      if (!afterChar || !isIdentPart(afterChar)) {
        const unit = normalizeUnit(code);
        if (unit) {
          return { end, unit, isCompoundFeetInches: false };
        }
      }
    }
  }

  // 4. Word-based unit suffix with optional trailing period: in, in., mm, deg, ed., etc.
  if (isAsciiLetter(ch)) {
    let wordEnd = pos;
    while (wordEnd < len && isAsciiLetter(input[wordEnd])) {
      wordEnd += 1;
    }
    const afterWord = wordEnd < len ? input[wordEnd] : '';
    // Do not treat prefixes of longer alphanumeric identifiers (e.g. "p1") as units.
    if (afterWord && (isDigit(afterWord) || afterWord === '_')) {
      return null;
    }
    const word = input.slice(pos, wordEnd);

    // Prefer dotted abbreviation form (e.g. "ed.", "in.", "ft.", "deg.") when present.
    if (afterWord === '.') {
      const afterDot = wordEnd + 1 < len ? input[wordEnd + 1] : '';
      if (!afterDot || !isIdentPart(afterDot)) {
        const dottedUnit = normalizeUnit(`${word}.`);
        if (dottedUnit) {
          return { end: wordEnd + 1, unit: dottedUnit, isCompoundFeetInches: false };
        }
      }
    }

    const plainUnit = normalizeUnit(word);
    if (plainUnit) {
      return { end: wordEnd, unit: plainUnit, isCompoundFeetInches: false };
    }
  }

  return null;
}

/**
 * Tokenize a Visio ShapeSheet formula string into a stream of tokens ending with `eof`.
 */
export function tokenizeFormula(input: string): Token[] {
  const tokens: Token[] = [];
  const len = input.length;
  let pos = 0;

  while (pos < len) {
    const ch = input[pos];

    // Skip whitespace
    if (isWhitespace(ch)) {
      pos += 1;
      continue;
    }

    // String literal with "" escaped quote semantics
    if (ch === '"') {
      const start = pos;
      pos += 1;
      let value = '';
      let closed = false;
      while (pos < len) {
        if (input[pos] === '"') {
          if (pos + 1 < len && input[pos + 1] === '"') {
            value += '"';
            pos += 2;
          } else {
            pos += 1;
            closed = true;
            break;
          }
        } else {
          value += input[pos];
          pos += 1;
        }
      }
      if (!closed) {
        throw new FormulaSyntaxError('Unterminated string literal', start, input);
      }
      tokens.push({ type: 'string', value, start, end: pos });
      continue;
    }

    // Numeric literal with optional unit suffix
    // (When '.' immediately follows an ident or unitless number, it is a member dot like Sheet.5!)
    const prevToken = tokens[tokens.length - 1];
    const isLeadingDotFloat =
      ch === '.' &&
      pos + 1 < len &&
      isDigit(input[pos + 1]) &&
      !(
        prevToken !== undefined &&
        prevToken.end === pos &&
        (prevToken.type === 'ident' ||
          (prevToken.type === 'number' && prevToken.unit === undefined))
      );

    if (isDigit(ch) || isLeadingDotFloat) {
      const start = pos;

      while (pos < len && isDigit(input[pos])) {
        pos += 1;
      }
      if (pos < len && input[pos] === '.' && pos + 1 < len && isDigit(input[pos + 1])) {
        pos += 1;
        while (pos < len && isDigit(input[pos])) {
          pos += 1;
        }
      }

      // Scientific notation only when digits actually follow (so "1.5ed." is not misread)
      if (pos < len && (input[pos] === 'e' || input[pos] === 'E')) {
        let expPos = pos + 1;
        if (expPos < len && (input[expPos] === '+' || input[expPos] === '-')) {
          expPos += 1;
        }
        if (expPos < len && isDigit(input[expPos])) {
          pos = expPos;
          while (pos < len && isDigit(input[pos])) {
            pos += 1;
          }
        }
      }

      const numText = input.slice(start, pos);
      const baseValue = Number(numText);
      if (!Number.isFinite(baseValue)) {
        throw new FormulaSyntaxError(`Invalid numeric literal "${numText}"`, start, input);
      }

      const unitMatch = matchUnitSuffix(input, pos);
      if (unitMatch) {
        const end = unitMatch.end;
        const raw = input.slice(start, end);
        const unit = unitMatch.unit;
        let rawValue = baseValue;
        let numericValue: number;

        if (unitMatch.isCompoundFeetInches || unit === 'F.I' || unit === 'DT') {
          const parsed = parseMeasurement(raw, unit);
          numericValue = Number.isFinite(parsed.value)
            ? parsed.value
            : toInternalUnit(baseValue, unit);
          if (unitMatch.isCompoundFeetInches) {
            rawValue = numericValue;
          }
        } else {
          numericValue = toInternalUnit(baseValue, unit);
        }

        tokens.push({
          type: 'number',
          value: raw,
          start,
          end,
          rawValue,
          numericValue,
          unit,
        });
        pos = end;
      } else {
        tokens.push({
          type: 'number',
          value: numText,
          start,
          end: pos,
          rawValue: baseValue,
          numericValue: baseValue,
        });
      }
      continue;
    }

    // Identifiers (dotted cell/sheet references are joined cleanly by the parser)
    if (isIdentStart(ch)) {
      const start = pos;
      pos += 1;
      while (pos < len && isIdentPart(input[pos])) {
        pos += 1;
      }
      tokens.push({
        type: 'ident',
        value: input.slice(start, pos),
        start,
        end: pos,
      });
      continue;
    }

    // Two-character comparison operators: <>, <=, >=
    if (pos + 1 < len) {
      const two = input.slice(pos, pos + 2);
      if (two === '<>' || two === '<=' || two === '>=') {
        tokens.push({ type: 'operator', value: two, start: pos, end: pos + 2 });
        pos += 2;
        continue;
      }
    }

    // Single-character operators
    if (SINGLE_CHAR_OPERATORS.has(ch)) {
      tokens.push({ type: 'operator', value: ch, start: pos, end: pos + 1 });
      pos += 1;
      continue;
    }

    // Punctuation
    if (PUNCT_CHARS.has(ch)) {
      tokens.push({ type: 'punct', value: ch, start: pos, end: pos + 1 });
      pos += 1;
      continue;
    }

    throw new FormulaSyntaxError(`Unexpected character "${ch}"`, pos, input);
  }

  tokens.push({ type: 'eof', value: '', start: len, end: len });
  return tokens;
}

class FormulaParser {
  private readonly tokens: Token[];
  private readonly input: string;
  private index = 0;

  constructor(tokens: Token[], input: string) {
    this.tokens = tokens;
    this.input = input;
  }

  private peek(offset = 0): Token {
    const idx = this.index + offset;
    return this.tokens[idx < this.tokens.length ? idx : this.tokens.length - 1];
  }

  private advance(): Token {
    const tok = this.peek();
    if (this.index < this.tokens.length - 1) {
      this.index += 1;
    }
    return tok;
  }

  private checkOp(op: string): boolean {
    const tok = this.peek();
    return tok.type === 'operator' && tok.value === op;
  }

  private checkPunct(ch: string): boolean {
    const tok = this.peek();
    return tok.type === 'punct' && tok.value === ch;
  }

  private expectPunct(ch: string): Token {
    const tok = this.peek();
    if (tok.type === 'punct' && tok.value === ch) {
      return this.advance();
    }
    throw new FormulaSyntaxError(`Expected "${ch}"`, tok.start, this.input);
  }

  public parse(): AstNode {
    // Allow optional Excel-style leading "="
    if (this.checkOp('=')) {
      this.advance();
    }

    if (this.peek().type === 'eof') {
      throw new FormulaSyntaxError('Empty formula', this.peek().start, this.input);
    }

    const expr = this.parseComparison();

    if (this.peek().type !== 'eof') {
      const tok = this.peek();
      throw new FormulaSyntaxError(`Unexpected token "${tok.value}"`, tok.start, this.input);
    }

    return expr;
  }

  private parseComparison(): AstNode {
    let left = this.parseConcat();
    while (
      this.checkOp('=') ||
      this.checkOp('<>') ||
      this.checkOp('<') ||
      this.checkOp('<=') ||
      this.checkOp('>') ||
      this.checkOp('>=')
    ) {
      const op = this.advance().value as BinaryOp;
      const right = this.parseConcat();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  }

  private parseConcat(): AstNode {
    let left = this.parseAdditive();
    while (this.checkOp('&')) {
      this.advance();
      const right = this.parseAdditive();
      left = { kind: 'binary', op: '&', left, right };
    }
    return left;
  }

  private parseAdditive(): AstNode {
    let left = this.parseMultiplicative();
    while (this.checkOp('+') || this.checkOp('-')) {
      const op = this.advance().value as '+' | '-';
      const right = this.parseMultiplicative();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  }

  private parseMultiplicative(): AstNode {
    let left = this.parsePower();
    while (this.checkOp('*') || this.checkOp('/')) {
      const op = this.advance().value as '*' | '/';
      const right = this.parsePower();
      left = { kind: 'binary', op, left, right };
    }
    return left;
  }

  private parsePower(): AstNode {
    const left = this.parseUnary();
    if (this.checkOp('^')) {
      this.advance();
      // Right-associative: 2^3^2 -> 2^(3^2); also allows 2^-3 via parseUnary on right.
      const right = this.parsePower();
      return { kind: 'binary', op: '^', left, right };
    }
    return left;
  }

  private parseUnary(): AstNode {
    if (this.checkOp('+') || this.checkOp('-')) {
      const op = this.advance().value as '+' | '-';
      return { kind: 'unary', op, operand: this.parseUnary() };
    }

    const tok = this.peek();
    if (tok.type === 'ident' && tok.value.toUpperCase() === 'NOT') {
      const next = this.peek(1);
      // Treat NOT(...) as a CallNode; treat bare prefix `NOT expr` as UnaryNode.
      const isCall = next.type === 'punct' && next.value === '(';
      const isMemberRef =
        next.type === 'operator' && (next.value === '.' || next.value === '!');
      if (!isCall && !isMemberRef && next.type !== 'eof') {
        this.advance();
        return { kind: 'unary', op: 'NOT', operand: this.parseUnary() };
      }
    }

    return this.parsePrimary();
  }

  private parsePrimary(): AstNode {
    const tok = this.peek();

    if (tok.type === 'number') {
      this.advance();
      const rawValue = tok.rawValue ?? Number(tok.value);
      const value = tok.numericValue ?? rawValue;
      const node: NumberNode = {
        kind: 'number',
        value,
        rawValue,
        raw: tok.value,
      };
      if (tok.unit !== undefined) {
        node.unit = tok.unit;
      }
      return node;
    }

    if (tok.type === 'string') {
      this.advance();
      return { kind: 'string', value: tok.value };
    }

    if (tok.type === 'punct' && tok.value === '(') {
      this.advance();
      const expr = this.parseComparison();
      this.expectPunct(')');
      return expr;
    }

    if (tok.type === 'ident') {
      return this.parseIdentOrRefOrCall();
    }

    throw new FormulaSyntaxError(
      tok.type === 'eof' ? 'Unexpected end of formula' : `Unexpected token "${tok.value}"`,
      tok.start,
      this.input,
    );
  }

  private readDottedName(): { text: string; start: number; end: number; segmentCount: number } {
    const first = this.peek();
    if (first.type !== 'ident') {
      throw new FormulaSyntaxError(`Expected identifier`, first.start, this.input);
    }
    this.advance();

    const start = first.start;
    let end = first.end;
    let text = first.value;
    let segmentCount = 1;

    while (this.checkOp('.')) {
      this.advance();
      const seg = this.peek();
      if (seg.type === 'ident') {
        this.advance();
        text += `.${seg.value}`;
        end = seg.end;
        segmentCount += 1;
      } else if (seg.type === 'number' && !seg.unit && /^\d+(?:\.\d+)*$/.test(seg.value)) {
        this.advance();
        text += `.${seg.value}`;
        end = seg.end;
        segmentCount += 1;
      } else {
        throw new FormulaSyntaxError(
          'Expected cell or row name after "."',
          seg.start,
          this.input,
        );
      }
    }

    return { text, start, end, segmentCount };
  }

  private parseBracketedName(): string {
    const open = this.expectPunct('[');
    let depth = 1;
    let close: Token | undefined;

    while (this.peek().type !== 'eof') {
      const t = this.advance();
      if (t.type === 'punct' && t.value === '[') {
        depth += 1;
      } else if (t.type === 'punct' && t.value === ']') {
        depth -= 1;
        if (depth === 0) {
          close = t;
          break;
        }
      }
    }

    if (!close) {
      throw new FormulaSyntaxError('Unterminated "[" in page reference', open.start, this.input);
    }

    const raw = this.input.slice(open.end, close.start).trim();
    if (raw === '') {
      throw new FormulaSyntaxError('Empty page name in Pages[...]', open.start, this.input);
    }

    if (raw.length >= 2 && raw.startsWith('"') && raw.endsWith('"')) {
      return raw.slice(1, -1).replace(/""/g, '"');
    }
    return raw;
  }

  private parseIdentOrRefOrCall(): AstNode {
    const head = this.readDottedName();

    // Page-scoped reference: Pages[Page-1]!PageWidth or Pages[Page-1]!Sheet.5!PinX
    if (
      head.segmentCount === 1 &&
      head.text.toUpperCase() === 'PAGES' &&
      this.checkPunct('[')
    ) {
      const pageName = this.parseBracketedName();
      if (!this.checkOp('!')) {
        const tok = this.peek();
        throw new FormulaSyntaxError(
          'Expected "!" after Pages[...]',
          tok.start,
          this.input,
        );
      }
      this.advance(); // consume '!'

      const nextName = this.readDottedName();
      if (this.checkOp('!')) {
        this.advance(); // consume second '!'
        const cellName = this.readDottedName();
        return {
          kind: 'cellRef',
          pageName,
          sheet: nextName.text,
          cell: cellName.text,
          raw: this.input.slice(head.start, cellName.end),
        };
      }

      return {
        kind: 'cellRef',
        pageName,
        sheet: 'ThePage',
        cell: nextName.text,
        raw: this.input.slice(head.start, nextName.end),
      };
    }

    // Cross-sheet reference: Sheet.5!PinX, ThePage!PageWidth, TheDoc!OutputFormat
    if (this.checkOp('!')) {
      this.advance(); // consume '!'
      const cellName = this.readDottedName();
      return {
        kind: 'cellRef',
        sheet: head.text,
        cell: cellName.text,
        raw: this.input.slice(head.start, cellName.end),
      };
    }

    // Function call: FUNC(arg1, arg2, ...)
    if (this.checkPunct('(')) {
      if (head.segmentCount > 1) {
        throw new FormulaSyntaxError(
          `Invalid function name "${head.text}"`,
          head.start,
          this.input,
        );
      }
      this.advance(); // consume '('
      const args: AstNode[] = [];

      if (!this.checkPunct(')')) {
        while (true) {
          if (this.checkPunct(',') || this.checkPunct(')')) {
            args.push({ kind: 'empty' });
          } else {
            args.push(this.parseComparison());
          }
          if (this.checkPunct(',')) {
            this.advance();
            continue;
          }
          break;
        }
      }

      this.expectPunct(')');
      return {
        kind: 'call',
        name: head.text.toUpperCase(),
        args,
      };
    }

    // Bare boolean literals
    if (head.segmentCount === 1) {
      const upper = head.text.toUpperCase();
      if (upper === 'TRUE') return { kind: 'boolean', value: true };
      if (upper === 'FALSE') return { kind: 'boolean', value: false };
    }

    // Local cell reference (including bareword "Inh")
    return {
      kind: 'cellRef',
      cell: head.text,
      raw: this.input.slice(head.start, head.end),
    };
  }
}

/**
 * Parse a Visio ShapeSheet formula into an AST.
 * Handles optional leading `=`, Visio operator precedence, empty function args,
 * and special sentinel formulas (`Inh` as cellRef, `No Formula` as empty).
 */
export function parseFormula(input: string): AstNode {
  const trimmed = input.trim();
  if (/^No\s+Formula$/i.test(trimmed)) {
    return { kind: 'empty' };
  }
  const tokens = tokenizeFormula(input);
  const parser = new FormulaParser(tokens, input);
  return parser.parse();
}

/**
 * Traverse an AST depth-first and return unique `CellRefNode`s in first-seen order
 * for building the ShapeSheet dependency DAG.
 */
export function extractCellRefs(ast: AstNode): CellRefNode[] {
  const refs: CellRefNode[] = [];
  const seen = new Set<string>();

  const visit = (node: AstNode): void => {
    switch (node.kind) {
      case 'cellRef': {
        const key = `${node.pageName ?? ''}!${node.sheet ?? ''}!${node.cell}`.toUpperCase();
        if (!seen.has(key)) {
          seen.add(key);
          refs.push(node);
        }
        return;
      }
      case 'unary':
        visit(node.operand);
        return;
      case 'binary':
        visit(node.left);
        visit(node.right);
        return;
      case 'call':
        for (const arg of node.args) {
          visit(arg);
        }
        return;
      case 'number':
      case 'string':
      case 'boolean':
      case 'empty':
        return;
    }
  };

  visit(ast);
  return refs;
}
