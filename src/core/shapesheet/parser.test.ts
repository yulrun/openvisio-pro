import { describe, expect, it } from 'vitest';
import {
  FormulaSyntaxError,
  extractCellRefs,
  parseFormula,
  tokenizeFormula,
  type AstNode,
  type BinaryNode,
  type CallNode,
  type CellRefNode,
  type NumberNode,
  type UnaryNode,
} from './parser';

describe('tokenizeFormula', () => {
  it('tokenizes plain numbers, decimals, leading dot, and scientific notation', () => {
    const tokens = tokenizeFormula('0 42 2.5 .75 1e3 1.5E-2');
    expect(tokens.map((t) => t.type)).toEqual([
      'number',
      'number',
      'number',
      'number',
      'number',
      'number',
      'eof',
    ]);
    expect(tokens.slice(0, 6).map((t) => t.numericValue)).toEqual([0, 42, 2.5, 0.75, 1000, 0.015]);
  });

  it('tokenizes numbers with attached and spaced Visio units', () => {
    const tokens = tokenizeFormula('2.5 in 45 deg 50% 12 pt 5 mm 1.5 ed. 12 eh. 3\' 6"');
    expect(tokens.slice(0, 8)).toMatchObject([
      { type: 'number', value: '2.5 in', rawValue: 2.5, numericValue: 2.5, unit: 'IN' },
      { type: 'number', value: '45 deg', rawValue: 45, unit: 'DEG' },
      { type: 'number', value: '50%', rawValue: 50, numericValue: 0.5, unit: 'PER' },
      { type: 'number', value: '12 pt', rawValue: 12, unit: 'PT' },
      { type: 'number', value: '5 mm', rawValue: 5, unit: 'MM' },
      { type: 'number', value: '1.5 ed.', rawValue: 1.5, numericValue: 1.5, unit: 'DT' },
      { type: 'number', value: '12 eh.', rawValue: 12, numericValue: 0.5, unit: 'DT' },
      { type: 'number', value: '3\' 6"', rawValue: 42, numericValue: 42, unit: 'F.I' },
    ]);
    expect(tokens[1].numericValue).toBeCloseTo(Math.PI / 4, 10);
    expect(tokens[3].numericValue).toBeCloseTo(12 / 72, 10);
    expect(tokens[4].numericValue).toBeCloseTo(5 / 25.4, 10);
  });

  it('handles tight units without space and does not misread duration e as exponent', () => {
    const tokens = tokenizeFormula('10mm+5cm+1.5ed.+2m+45°');
    expect(tokens.map((t) => [t.type, t.value, t.unit])).toEqual([
      ['number', '10mm', 'MM'],
      ['operator', '+', undefined],
      ['number', '5cm', 'CM'],
      ['operator', '+', undefined],
      ['number', '1.5ed.', 'DT'],
      ['operator', '+', undefined],
      ['number', '2m', 'M'],
      ['operator', '+', undefined],
      ['number', '45°', 'DEG'],
      ['eof', '', undefined],
    ]);
  });

  it('does not swallow whitespace before +/- or consume unrelated identifier words', () => {
    const math = tokenizeFormula('2 - 1 + 3');
    expect(math.map((t) => [t.type, t.value])).toEqual([
      ['number', '2'],
      ['operator', '-'],
      ['number', '1'],
      ['operator', '+'],
      ['number', '3'],
      ['eof', ''],
    ]);

    const word = tokenizeFormula('2 AND 3');
    expect(word.map((t) => [t.type, t.value])).toEqual([
      ['number', '2'],
      ['ident', 'AND'],
      ['number', '3'],
      ['eof', ''],
    ]);

    const identDigit = tokenizeFormula('2 p1');
    expect(identDigit.map((t) => [t.type, t.value])).toEqual([
      ['number', '2'],
      ['ident', 'p1'],
      ['eof', ''],
    ]);
  });

  it('tokenizes compound feet-inches variants', () => {
    const a = tokenizeFormula("3'6\"");
    expect(a[0]).toMatchObject({ type: 'number', numericValue: 42, unit: 'F.I' });

    const b = tokenizeFormula('3\' 6 1/2"');
    expect(b[0]).toMatchObject({ type: 'number', numericValue: 42.5, unit: 'F.I' });

    const c = tokenizeFormula('3 ft 6 in');
    expect(c[0]).toMatchObject({ type: 'number', numericValue: 42, unit: 'F.I' });
  });

  it('tokenizes double-quoted strings with "" escaped quotes', () => {
    const tokens = tokenizeFormula('"" "hello" "say ""hi"""');
    expect(tokens.slice(0, 3)).toMatchObject([
      { type: 'string', value: '' },
      { type: 'string', value: 'hello' },
      { type: 'string', value: 'say "hi"' },
    ]);
  });

  it('tokenizes all operators and punctuation', () => {
    const tokens = tokenizeFormula('+ - * / ^ & = <> < <= > >= ! . ( ) , [ ]');
    expect(tokens.slice(0, -1).map((t) => [t.type, t.value])).toEqual([
      ['operator', '+'],
      ['operator', '-'],
      ['operator', '*'],
      ['operator', '/'],
      ['operator', '^'],
      ['operator', '&'],
      ['operator', '='],
      ['operator', '<>'],
      ['operator', '<'],
      ['operator', '<='],
      ['operator', '>'],
      ['operator', '>='],
      ['operator', '!'],
      ['operator', '.'],
      ['punct', '('],
      ['punct', ')'],
      ['punct', ','],
      ['punct', '['],
      ['punct', ']'],
    ]);
  });

  it('throws FormulaSyntaxError on unterminated string or unknown character', () => {
    expect(() => tokenizeFormula('"unterminated')).toThrow(FormulaSyntaxError);
    expect(() => tokenizeFormula('Width @ 2')).toThrow(FormulaSyntaxError);
  });
});

describe('parseFormula', () => {
  it('parses numbers with units, strings, and booleans', () => {
    expect(parseFormula('2.5 in')).toEqual<NumberNode>({
      kind: 'number',
      value: 2.5,
      rawValue: 2.5,
      unit: 'IN',
      raw: '2.5 in',
    });

    expect(parseFormula('"OpenVisio ""Pro"""')).toEqual({
      kind: 'string',
      value: 'OpenVisio "Pro"',
    });

    expect(parseFormula('true')).toEqual({ kind: 'boolean', value: true });
    expect(parseFormula('FALSE')).toEqual({ kind: 'boolean', value: false });
  });

  it('respects Visio operator precedence from lowest to highest', () => {
    // 1 + 2 * 3 = 7 & "x"  ->  ((1 + (2 * 3)) = (7 & "x"))
    const ast = parseFormula('1 + 2 * 3 = 7 & "x"') as BinaryNode;
    expect(ast.kind).toBe('binary');
    expect(ast.op).toBe('=');

    const left = ast.left as BinaryNode;
    expect(left.op).toBe('+');
    expect((left.left as NumberNode).value).toBe(1);
    expect((left.right as BinaryNode).op).toBe('*');

    const right = ast.right as BinaryNode;
    expect(right.op).toBe('&');
    expect((right.left as NumberNode).value).toBe(7);
  });

  it('parses exponentiation as right-associative and handles unary minus with power', () => {
    const rightAssoc = parseFormula('2 ^ 3 ^ 2') as BinaryNode;
    expect(rightAssoc.op).toBe('^');
    expect((rightAssoc.left as NumberNode).value).toBe(2);
    expect((rightAssoc.right as BinaryNode).op).toBe('^');
    expect(((rightAssoc.right as BinaryNode).left as NumberNode).value).toBe(3);
    expect(((rightAssoc.right as BinaryNode).right as NumberNode).value).toBe(2);

    // Visio/Excel precedence: -2^2 -> (-2)^2
    const negBase = parseFormula('-2^2') as BinaryNode;
    expect(negBase.op).toBe('^');
    expect((negBase.left as UnaryNode).kind).toBe('unary');
    expect((negBase.left as UnaryNode).op).toBe('-');
    expect((negBase.right as NumberNode).value).toBe(2);

    // Negative exponent: 2^-3 -> 2^(-3)
    const negExp = parseFormula('2^-3') as BinaryNode;
    expect(negExp.op).toBe('^');
    expect((negExp.left as NumberNode).value).toBe(2);
    expect((negExp.right as UnaryNode).op).toBe('-');
  });

  it('handles parenthesized expressions overriding precedence', () => {
    const ast = parseFormula('(1 + 2) * 3') as BinaryNode;
    expect(ast.op).toBe('*');
    expect((ast.left as BinaryNode).op).toBe('+');
    expect((ast.right as NumberNode).value).toBe(3);
  });

  it('parses unary +, -, NOT and function NOT(...)', () => {
    const uPlus = parseFormula('+Width') as UnaryNode;
    expect(uPlus).toEqual({
      kind: 'unary',
      op: '+',
      operand: { kind: 'cellRef', cell: 'Width', raw: 'Width' },
    });

    const uNot = parseFormula('NOT FALSE') as UnaryNode;
    expect(uNot).toEqual({
      kind: 'unary',
      op: 'NOT',
      operand: { kind: 'boolean', value: false },
    });

    const fnNot = parseFormula('not(Width=0)') as CallNode;
    expect(fnNot.kind).toBe('call');
    expect(fnNot.name).toBe('NOT');
    expect(fnNot.args).toHaveLength(1);
    expect(fnNot.args[0].kind).toBe('binary');
  });

  it('parses function calls with uppercase names and omitted empty arguments', () => {
    const call1 = parseFormula('guard(Width*0.5)') as CallNode;
    expect(call1.kind).toBe('call');
    expect(call1.name).toBe('GUARD');
    expect(call1.args).toHaveLength(1);

    const call2 = parseFormula('SETATREF(PinX,,1)') as CallNode;
    expect(call2).toEqual<CallNode>({
      kind: 'call',
      name: 'SETATREF',
      args: [
        { kind: 'cellRef', cell: 'PinX', raw: 'PinX' },
        { kind: 'empty' },
        { kind: 'number', value: 1, rawValue: 1, raw: '1' },
      ],
    });

    const call3 = parseFormula('FOO(,1,)') as CallNode;
    expect(call3.args.map((a) => a.kind)).toEqual(['empty', 'number', 'empty']);

    const call4 = parseFormula('PI()') as CallNode;
    expect(call4).toEqual({ kind: 'call', name: 'PI', args: [] });

    const call5 = parseFormula('FOO(,)') as CallNode;
    expect(call5.args.map((a) => a.kind)).toEqual(['empty', 'empty']);
  });

  it('parses all Visio cell reference syntaxes', () => {
    const cases: Array<[string, CellRefNode]> = [
      ['Width', { kind: 'cellRef', cell: 'Width', raw: 'Width' }],
      ['Geometry1.X1', { kind: 'cellRef', cell: 'Geometry1.X1', raw: 'Geometry1.X1' }],
      ['Prop.Cost.Label', { kind: 'cellRef', cell: 'Prop.Cost.Label', raw: 'Prop.Cost.Label' }],
      ['User.Version', { kind: 'cellRef', cell: 'User.Version', raw: 'User.Version' }],
      ['Controls.Row_1.X', { kind: 'cellRef', cell: 'Controls.Row_1.X', raw: 'Controls.Row_1.X' }],
      ['Connections.X1', { kind: 'cellRef', cell: 'Connections.X1', raw: 'Connections.X1' }],
      ['Sheet.5!PinX', { kind: 'cellRef', sheet: 'Sheet.5', cell: 'PinX', raw: 'Sheet.5!PinX' }],
      [
        'ThePage!PageWidth',
        { kind: 'cellRef', sheet: 'ThePage', cell: 'PageWidth', raw: 'ThePage!PageWidth' },
      ],
      [
        'TheDoc!OutputFormat',
        { kind: 'cellRef', sheet: 'TheDoc', cell: 'OutputFormat', raw: 'TheDoc!OutputFormat' },
      ],
      [
        'Pages[Page-1]!PageWidth',
        {
          kind: 'cellRef',
          pageName: 'Page-1',
          sheet: 'ThePage',
          cell: 'PageWidth',
          raw: 'Pages[Page-1]!PageWidth',
        },
      ],
      [
        'Pages[Page-1]!Sheet.5!PinX',
        {
          kind: 'cellRef',
          pageName: 'Page-1',
          sheet: 'Sheet.5',
          cell: 'PinX',
          raw: 'Pages[Page-1]!Sheet.5!PinX',
        },
      ],
    ];

    for (const [formula, expected] of cases) {
      expect(parseFormula(formula)).toEqual(expected);
    }
  });

  it('parses optional leading "=" (Excel-style formulas)', () => {
    expect(parseFormula('=Width*0.5')).toEqual(parseFormula('Width*0.5'));
  });

  it('handles special barewords Inh and No Formula gracefully', () => {
    expect(parseFormula('Inh')).toEqual<CellRefNode>({
      kind: 'cellRef',
      cell: 'Inh',
      raw: 'Inh',
    });
    expect(parseFormula('No Formula')).toEqual<AstNode>({ kind: 'empty' });
    expect(parseFormula('no formula')).toEqual<AstNode>({ kind: 'empty' });
  });

  it('parses complex real-world Visio glue and comparison formulas', () => {
    const glue = parseFormula('PAR(PNT(Sheet.5!Connections.X1, Sheet.5!Connections.Y1))') as CallNode;
    expect(glue.name).toBe('PAR');
    const pnt = glue.args[0] as CallNode;
    expect(pnt.name).toBe('PNT');
    expect(pnt.args).toEqual([
      {
        kind: 'cellRef',
        sheet: 'Sheet.5',
        cell: 'Connections.X1',
        raw: 'Sheet.5!Connections.X1',
      },
      {
        kind: 'cellRef',
        sheet: 'Sheet.5',
        cell: 'Connections.Y1',
        raw: 'Sheet.5!Connections.Y1',
      },
    ]);

    const cmp = parseFormula('IF(Width<>0, Height<=10 in, Width>=2 in)') as CallNode;
    expect(cmp.name).toBe('IF');
    expect((cmp.args[0] as BinaryNode).op).toBe('<>');
    expect((cmp.args[1] as BinaryNode).op).toBe('<=');
    expect((cmp.args[2] as BinaryNode).op).toBe('>=');
  });

  it('throws FormulaSyntaxError with position and input on invalid formulas', () => {
    const badFormulas = [
      '',
      '   ',
      '=',
      'Width +',
      '(Width * 2',
      'Width * 2)',
      '1 2',
      'Width.',
      'Prop.Cost(1)',
      'Pages[Page-1]',
      'Pages[]!PageWidth',
      'Pages[Page-1!PageWidth',
      '"missing end quote',
      'Width & #ERR',
    ];

    for (const formula of badFormulas) {
      try {
        parseFormula(formula);
        expect.unreachable(`Expected FormulaSyntaxError for "${formula}"`);
      } catch (err) {
        expect(err).toBeInstanceOf(FormulaSyntaxError);
        const synErr = err as FormulaSyntaxError;
        expect(synErr.input).toBe(formula);
        expect(synErr.position).toBeGreaterThanOrEqual(0);
      }
    }
  });
});

describe('extractCellRefs', () => {
  it('returns unique cell references in depth-first first-seen order', () => {
    const ast = parseFormula(
      'IF(Width > 0, Sheet.5!PinX + width + ThePage!PageWidth + Pages[Page-1]!PageWidth + Sheet.5!PinX, Prop.Cost.Label)',
    );
    const refs = extractCellRefs(ast);
    expect(refs.map((r) => r.raw)).toEqual([
      'Width',
      'Sheet.5!PinX',
      'ThePage!PageWidth',
      'Pages[Page-1]!PageWidth',
      'Prop.Cost.Label',
    ]);
  });

  it('returns an empty array for pure constant formulas', () => {
    expect(extractCellRefs(parseFormula('1 + 2 * PI()'))).toEqual([]);
    expect(extractCellRefs(parseFormula('No Formula'))).toEqual([]);
  });
});
