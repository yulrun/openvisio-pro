import { describe, expect, it, vi } from 'vitest';
import {
  BUILTIN_FUNCTION_NAMES,
  asBoolean,
  asNumber,
  asString,
  boolVal,
  emptyVal,
  errVal,
  evaluateBuiltinFunction,
  formatColorHex,
  isBuiltinFunction,
  isErrorVal,
  numVal,
  pntVal,
  strVal,
  type FormulaValue,
} from '@/core/shapesheet/functions';
import { dateToVisioSerial } from '@/core/units/units';

const evalFn = (name: string, ...args: FormulaValue[]) =>
  evaluateBuiltinFunction(name, args);

describe('FormulaValue helpers', () => {
  it('constructs and coerces values accurately', () => {
    expect(numVal(3.5, 'IN')).toEqual({ kind: 'number', value: 3.5, unit: 'IN' });
    expect(numVal(-0)).toEqual({ kind: 'number', value: 0 });
    expect(strVal('hello')).toEqual({ kind: 'string', value: 'hello' });
    expect(boolVal(true)).toEqual({ kind: 'boolean', value: true });
    expect(pntVal(1, 2, 'MM')).toEqual({ kind: 'point', x: 1, y: 2, unit: 'MM' });
    expect(emptyVal()).toEqual({ kind: 'empty' });
    expect(errVal('#REF!')).toEqual({ kind: 'error', code: '#REF!' });

    expect(isErrorVal(errVal('#N/A'))).toBe(true);
    expect(isErrorVal(numVal(1))).toBe(false);

    expect(asNumber(numVal(4.2))).toBe(4.2);
    expect(asNumber(boolVal(true))).toBe(1);
    expect(asNumber(boolVal(false))).toBe(0);
    expect(asNumber(emptyVal())).toBe(0);
    expect(asNumber(strVal('  12.5  '))).toBe(12.5);
    expect(asNumber(strVal(''))).toBe(0);
    expect(asNumber(strVal('abc'))).toBeNull();
    expect(asNumber(pntVal(1, 2))).toBeNull();
    expect(asNumber(errVal('#VALUE!'))).toBeNull();

    expect(asString(numVal(42))).toBe('42');
    expect(asString(boolVal(true))).toBe('TRUE');
    expect(asString(boolVal(false))).toBe('FALSE');
    expect(asString(pntVal(2, 3))).toBe('PNT(2,3)');
    expect(asString(emptyVal())).toBe('');
    expect(asString(errVal('#DIV/0!'))).toBe('#DIV/0!');

    expect(asBoolean(boolVal(true))).toBe(true);
    expect(asBoolean(numVal(0))).toBe(false);
    expect(asBoolean(numVal(-1))).toBe(true);
    expect(asBoolean(strVal(''))).toBe(false);
    expect(asBoolean(strVal('0'))).toBe(false);
    expect(asBoolean(strVal('false'))).toBe(false);
    expect(asBoolean(strVal('yes'))).toBe(true);
    expect(asBoolean(emptyVal())).toBe(false);
    expect(asBoolean(errVal('#NUM!'))).toBe(false);
    expect(asBoolean(pntVal(0, 0))).toBe(false);
    expect(asBoolean(pntVal(0, 1))).toBe(true);

    expect(formatColorHex(255, 0, 128)).toBe('#FF0080');
    expect(formatColorHex(-10, 300, 15.6)).toBe('#00FF10');
  });

  it('handles case-insensitive lookup and unknown function names', () => {
    expect(BUILTIN_FUNCTION_NAMES.length).toBeGreaterThanOrEqual(80);
    expect(isBuiltinFunction('sin')).toBe(true);
    expect(isBuiltinFunction('SIN')).toBe(true);
    expect(isBuiltinFunction('LoCtoPaR')).toBe(true);
    expect(isBuiltinFunction('DOESNOTEXIST')).toBe(false);
    expect(evalFn('doesNotExist', numVal(1))).toEqual(errVal('#NAME?'));
    expect(evalFn('abs', numVal(-7))).toEqual(numVal(7));
  });
});

describe('Control & Logic functions', () => {
  it('evaluates IF without propagating unselected branch errors', () => {
    expect(evalFn('IF', boolVal(true), numVal(10), errVal('#DIV/0!'))).toEqual(numVal(10));
    expect(evalFn('IF', boolVal(false), errVal('#REF!'), strVal('ok'))).toEqual(strVal('ok'));
    expect(evalFn('IF', numVal(0), numVal(1), numVal(2))).toEqual(numVal(2));
    expect(evalFn('IF', numVal(1), numVal(1))).toEqual(numVal(1));
    expect(evalFn('IF', numVal(0), numVal(1))).toEqual(boolVal(false));
    expect(evalFn('IF', errVal('#VALUE!'), numVal(1), numVal(2))).toEqual(errVal('#VALUE!'));
    expect(evalFn('IF', boolVal(true))).toEqual(errVal('#VALUE!'));
  });

  it('evaluates AND, OR, NOT', () => {
    expect(evalFn('AND', boolVal(true), numVal(1), strVal('x'))).toEqual(boolVal(true));
    expect(evalFn('AND', boolVal(true), numVal(0))).toEqual(boolVal(false));
    expect(evalFn('AND', boolVal(true), errVal('#REF!'))).toEqual(errVal('#REF!'));
    expect(evalFn('AND')).toEqual(errVal('#VALUE!'));

    expect(evalFn('OR', boolVal(false), numVal(0), numVal(5))).toEqual(boolVal(true));
    expect(evalFn('OR', boolVal(false), strVal(''))).toEqual(boolVal(false));
    expect(evalFn('OR', boolVal(false), errVal('#NUM!'))).toEqual(errVal('#NUM!'));
    expect(evalFn('OR')).toEqual(errVal('#VALUE!'));

    expect(evalFn('NOT', boolVal(true))).toEqual(boolVal(false));
    expect(evalFn('NOT', numVal(0))).toEqual(boolVal(true));
    expect(evalFn('NOT', errVal('#N/A'))).toEqual(errVal('#N/A'));
  });

  it('evaluates GUARD, THEMEGUARD, SETATREF, SETATREFEXPR, DEPENDSON, NOFORMULA', () => {
    expect(evalFn('GUARD', numVal(4.5, 'IN'))).toEqual(numVal(4.5, 'IN'));
    expect(evalFn('THEMEGUARD', strVal('#FF0000'))).toEqual(strVal('#FF0000'));
    expect(evalFn('SETATREF', numVal(2), numVal(3))).toEqual(numVal(2));
    expect(evalFn('SETATREFEXPR', numVal(9))).toEqual(numVal(9));
    expect(evalFn('SETATREFEXPR')).toEqual(numVal(0));
    expect(evalFn('DEPENDSON', numVal(1), numVal(2))).toEqual(numVal(0));
    expect(evalFn('NOFORMULA')).toEqual(emptyVal());
  });

  it('distinguishes ISERR, ISERRNA, ISERROR', () => {
    expect(evalFn('ISERR', errVal('#DIV/0!'))).toEqual(boolVal(true));
    expect(evalFn('ISERR', errVal('#N/A'))).toEqual(boolVal(false));
    expect(evalFn('ISERR', numVal(1))).toEqual(boolVal(false));

    expect(evalFn('ISERRNA', errVal('#N/A'))).toEqual(boolVal(true));
    expect(evalFn('ISERRNA', errVal('#REF!'))).toEqual(boolVal(false));

    expect(evalFn('ISERROR', errVal('#N/A'))).toEqual(boolVal(true));
    expect(evalFn('ISERROR', errVal('#VALUE!'))).toEqual(boolVal(true));
    expect(evalFn('ISERROR', strVal('ok'))).toEqual(boolVal(false));
  });
});

describe('Math & Trig functions', () => {
  it('evaluates basic arithmetic and rounding functions', () => {
    expect(evalFn('ABS', numVal(-3.5, 'IN'))).toEqual(numVal(3.5, 'IN'));
    expect(evalFn('SIGN', numVal(-42))).toEqual(numVal(-1));
    expect(evalFn('SIGN', numVal(0))).toEqual(numVal(0));
    expect(evalFn('SIGN', numVal(99))).toEqual(numVal(1));
    expect(evalFn('MIN', numVal(5), numVal(-2), numVal(3))).toEqual(numVal(-2));
    expect(evalFn('MAX', numVal(5), numVal(-2), numVal(3))).toEqual(numVal(5));
    expect(evalFn('SUM', numVal(1), numVal(2.5), numVal(3.5))).toEqual(numVal(7));
    expect(evalFn('SUM')).toEqual(numVal(0));

    expect(evalFn('INT', numVal(3.9))).toEqual(numVal(3));
    expect(evalFn('INT', numVal(-3.1))).toEqual(numVal(-4));
    expect(evalFn('TRUNC', numVal(-3.9))).toEqual(numVal(-3));
    expect(evalFn('TRUNC', numVal(3.14159), numVal(2))).toEqual(numVal(3.14));
    expect(evalFn('ROUND', numVal(1.5))).toEqual(numVal(2));
    expect(evalFn('ROUND', numVal(-1.5))).toEqual(numVal(-2));
    expect(evalFn('ROUND', numVal(3.14159), numVal(3))).toEqual(numVal(3.142));
    expect(evalFn('FLOOR', numVal(7.8), numVal(2))).toEqual(numVal(6));
    expect(evalFn('FLOOR', numVal(7.8), numVal(0))).toEqual(errVal('#DIV/0!'));
    expect(evalFn('CEILING', numVal(7.1), numVal(2))).toEqual(numVal(8));
    expect(evalFn('CEILING', numVal(7.1), numVal(0))).toEqual(errVal('#DIV/0!'));
  });

  it('evaluates BOUND for both clamp (type 0) and exclude (type 1)', () => {
    expect(evalFn('BOUND', numVal(5, 'IN'), numVal(0), numVal(0), numVal(10))).toEqual(numVal(5, 'IN'));
    expect(evalFn('BOUND', numVal(-3, 'IN'), numVal(0), numVal(0), numVal(10))).toEqual(numVal(0, 'IN'));
    expect(evalFn('BOUND', numVal(15, 'IN'), numVal(0), numVal(10), numVal(0))).toEqual(numVal(10, 'IN'));
    // Multi-interval clamp
    expect(evalFn('BOUND', numVal(11), numVal(0), numVal(0), numVal(5), numVal(10), numVal(15))).toEqual(numVal(11));
    expect(evalFn('BOUND', numVal(6), numVal(0), numVal(0), numVal(5), numVal(10), numVal(15))).toEqual(numVal(5));

    // Type 1: exclude interval (push out to nearest bound)
    expect(evalFn('BOUND', numVal(2), numVal(1), numVal(0), numVal(10))).toEqual(numVal(0));
    expect(evalFn('BOUND', numVal(8), numVal(1), numVal(0), numVal(10))).toEqual(numVal(10));
    expect(evalFn('BOUND', numVal(12), numVal(1), numVal(0), numVal(10))).toEqual(numVal(12));
    expect(evalFn('BOUND', numVal(5), numVal(2), numVal(0), numVal(10))).toEqual(errVal('#VALUE!'));
  });

  it('evaluates roots, powers, logs, modulus, and domain errors', () => {
    expect(evalFn('SQRT', numVal(9))).toEqual(numVal(3));
    expect(evalFn('SQRT', numVal(-1))).toEqual(errVal('#NUM!'));
    expect(evalFn('POW', numVal(2), numVal(10))).toEqual(numVal(1024));
    expect(evalFn('POW', numVal(0), numVal(-1))).toEqual(errVal('#DIV/0!'));
    expect(evalFn('POW', numVal(-1), numVal(0.5))).toEqual(errVal('#NUM!'));

    const exp1 = evalFn('EXP', numVal(1));
    expect(exp1.kind).toBe('number');
    if (exp1.kind === 'number') expect(exp1.value).toBeCloseTo(Math.E, 10);

    const lnE = evalFn('LN', numVal(Math.E));
    expect(lnE.kind).toBe('number');
    if (lnE.kind === 'number') expect(lnE.value).toBeCloseTo(1, 10);
    expect(evalFn('LN', numVal(0))).toEqual(errVal('#NUM!'));
    expect(evalFn('LN', numVal(-5))).toEqual(errVal('#NUM!'));

    expect(evalFn('LOG10', numVal(1000))).toEqual(numVal(3));
    expect(evalFn('LOG10', numVal(-1))).toEqual(errVal('#NUM!'));

    expect(evalFn('MODULUS', numVal(5), numVal(3))).toEqual(numVal(2));
    expect(evalFn('MODULUS', numVal(-5), numVal(3))).toEqual(numVal(1));
    expect(evalFn('MODULUS', numVal(5), numVal(-3))).toEqual(numVal(-1));
    expect(evalFn('MODULUS', numVal(5), numVal(0))).toEqual(errVal('#DIV/0!'));
  });

  it('evaluates trig, angle conversion, HYPOT, and MAGNITUDE', () => {
    expect(evalFn('PI')).toEqual(numVal(Math.PI));
    expect(evalFn('SIN', numVal(0))).toEqual(numVal(0));
    expect(evalFn('COS', numVal(0))).toEqual(numVal(1));
    expect(evalFn('TAN', numVal(0))).toEqual(numVal(0));

    const asin1 = evalFn('ASIN', numVal(1));
    expect(asin1.kind).toBe('number');
    if (asin1.kind === 'number') {
      expect(asin1.value).toBeCloseTo(Math.PI / 2, 10);
      expect(asin1.unit).toBe('RAD');
    }
    expect(evalFn('ASIN', numVal(2))).toEqual(errVal('#NUM!'));
    expect(evalFn('ACOS', numVal(-2))).toEqual(errVal('#NUM!'));

    const atan2 = evalFn('ATAN2', numVal(1), numVal(1));
    expect(atan2.kind).toBe('number');
    if (atan2.kind === 'number') expect(atan2.value).toBeCloseTo(Math.PI / 4, 10);
    expect(evalFn('ATAN2', numVal(0), numVal(0))).toEqual(numVal(0, 'RAD'));

    const rad180 = evalFn('RAD', numVal(180));
    expect(rad180.kind).toBe('number');
    if (rad180.kind === 'number') {
      expect(rad180.value).toBeCloseTo(Math.PI, 10);
      expect(rad180.unit).toBe('RAD');
    }
    const degPi = evalFn('DEG', numVal(Math.PI));
    expect(degPi.kind).toBe('number');
    if (degPi.kind === 'number') {
      expect(degPi.value).toBeCloseTo(180, 10);
      expect(degPi.unit).toBe('DEG');
    }

    const wrapped = evalFn('ANG360', numVal(-Math.PI / 2));
    expect(wrapped.kind).toBe('number');
    if (wrapped.kind === 'number') expect(wrapped.value).toBeCloseTo((3 * Math.PI) / 2, 10);

    expect(evalFn('HYPOT', numVal(3), numVal(4))).toEqual(numVal(5));
    expect(evalFn('MAGNITUDE', numVal(0), numVal(0), numVal(3), numVal(4))).toEqual(numVal(5));
    expect(evalFn('MAGNITUDE', numVal(1), numVal(2), numVal(4), numVal(6))).toEqual(numVal(5));
  });
});

describe('String & List functions', () => {
  it('evaluates LEN, LEFT, RIGHT, MID (1-based), UPPER, LOWER, TRIM', () => {
    expect(evalFn('LEN', strVal('OpenVisio'))).toEqual(numVal(9));
    expect(evalFn('LEFT', strVal('OpenVisio'), numVal(4))).toEqual(strVal('Open'));
    expect(evalFn('LEFT', strVal('OpenVisio'))).toEqual(strVal('O'));
    expect(evalFn('RIGHT', strVal('OpenVisio'), numVal(5))).toEqual(strVal('Visio'));
    expect(evalFn('RIGHT', strVal('OpenVisio'), numVal(0))).toEqual(strVal(''));
    expect(evalFn('MID', strVal('OpenVisio'), numVal(5), numVal(5))).toEqual(strVal('Visio'));
    expect(evalFn('MID', strVal('OpenVisio'), numVal(0), numVal(2))).toEqual(errVal('#VALUE!'));
    expect(evalFn('UPPER', strVal('visio'))).toEqual(strVal('VISIO'));
    expect(evalFn('LOWER', strVal('VISIO'))).toEqual(strVal('visio'));
    expect(evalFn('TRIM', strVal('  hello   world  '))).toEqual(strVal('hello world'));
  });

  it('evaluates FIND, SUBSTITUTE, STRSAME, STRSAMEEX, CHAR, CONCAT', () => {
    expect(evalFn('FIND', strVal('Vis'), strVal('OpenVisio'))).toEqual(numVal(5));
    expect(evalFn('FIND', strVal('o'), strVal('foo bar foo'), numVal(4))).toEqual(numVal(10));
    expect(evalFn('FIND', strVal('xyz'), strVal('OpenVisio'))).toEqual(errVal('#VALUE!'));

    expect(evalFn('SUBSTITUTE', strVal('a-b-a-c'), strVal('a'), strVal('X'))).toEqual(strVal('X-b-X-c'));
    expect(evalFn('SUBSTITUTE', strVal('a-b-a-c'), strVal('a'), strVal('X'), numVal(2))).toEqual(strVal('a-b-X-c'));
    expect(evalFn('SUBSTITUTE', strVal('a-b-a-c'), strVal('a'), strVal('X'), numVal(0))).toEqual(errVal('#VALUE!'));

    expect(evalFn('STRSAME', strVal('Visio'), strVal('visio'))).toEqual(boolVal(false));
    expect(evalFn('STRSAME', strVal('Visio'), strVal('visio'), numVal(1))).toEqual(boolVal(true));
    expect(evalFn('STRSAMEEX', strVal('Café'), strVal('cafe'), numVal(0), numVal(1 | 4))).toEqual(boolVal(true));

    expect(evalFn('CHAR', numVal(65))).toEqual(strVal('A'));
    expect(evalFn('CHAR', numVal(-1))).toEqual(errVal('#VALUE!'));
    expect(evalFn('CONCAT', strVal('W='), numVal(2.5), strVal(' in'))).toEqual(strVal('W=2.5 in'));
  });

  it('evaluates INDEX, LOOKUP (0-based, -1 when missing), LISTMEMBERCOUNT', () => {
    const list = strVal('Low;Medium;High');
    expect(evalFn('INDEX', numVal(0), list)).toEqual(strVal('Low'));
    expect(evalFn('INDEX', numVal(1), list)).toEqual(strVal('Medium'));
    expect(evalFn('INDEX', numVal(2), list)).toEqual(strVal('High'));
    expect(evalFn('INDEX', numVal(5), list)).toEqual(strVal(''));
    expect(evalFn('INDEX', numVal(5), list, strVal(';'), strVal('N/A'))).toEqual(strVal('N/A'));
    expect(evalFn('INDEX', numVal(1), strVal('a,b,c'), strVal(','))).toEqual(strVal('b'));

    expect(evalFn('LOOKUP', strVal('Medium'), list)).toEqual(numVal(1));
    expect(evalFn('LOOKUP', strVal('high'), list)).toEqual(numVal(2));
    expect(evalFn('LOOKUP', strVal('Critical'), list)).toEqual(numVal(-1));

    expect(evalFn('LISTMEMBERCOUNT', list)).toEqual(numVal(3));
    expect(evalFn('LISTMEMBERCOUNT', strVal(''))).toEqual(numVal(0));
    expect(evalFn('LISTMEMBERCOUNT', strVal('a|b|c|d'), strVal('|'))).toEqual(numVal(4));
  });

  it('evaluates FORMAT for numbers, percentages, currency, and dates', () => {
    expect(evalFn('FORMAT', numVal(3.1), strVal('0.00'))).toEqual(strVal('3.10'));
    expect(evalFn('FORMAT', numVal(0.256), strVal('0%'))).toEqual(strVal('26%'));
    expect(evalFn('FORMAT', numVal(0.256), strVal('0.0%'))).toEqual(strVal('25.6%'));
    expect(evalFn('FORMAT', numVal(12345.6), strVal('#,##0.00'))).toEqual(strVal('12,345.60'));
    expect(evalFn('FORMAT', numVal(-42.5), strVal('$#,##0.00'))).toEqual(strVal('-$42.50'));
    expect(evalFn('FORMAT', numVal(7), strVal('0000'))).toEqual(strVal('0007'));
    expect(evalFn('FORMAT', numVal(12.5), strVal('0.00 usd'))).toEqual(strVal('12.50 usd'));

    const serial = dateToVisioSerial(new Date(Date.UTC(2026, 11, 22, 14, 5, 9)));
    expect(evalFn('FORMAT', numVal(serial, 'DATE'), strVal('yyyy-MM-dd'))).toEqual(strVal('2026-12-22'));
    expect(evalFn('FORMAT', numVal(serial, 'DATE'), strVal('yyyy-MM-dd HH:mm:ss'))).toEqual(
      strVal('2026-12-22 14:05:09'),
    );
    expect(evalFn('FORMAT', numVal(serial, 'DATE'), strVal('MMM d, yyyy'))).toEqual(strVal('Dec 22, 2026'));
  });
});

describe('Color & Theme functions', () => {
  it('evaluates RGB, RGBA, HSL (0..240), and channel extractors', () => {
    expect(evalFn('RGB', numVal(43), numVal(87), numVal(154))).toEqual(strVal('#2B579A'));
    expect(evalFn('RGBA', numVal(255), numVal(0), numVal(0), numVal(255))).toEqual(strVal('#FF0000'));
    expect(evalFn('RGBA', numVal(255), numVal(0), numVal(0), numVal(128))).toEqual(
      strVal('rgba(255, 0, 0, 0.502)'),
    );

    expect(evalFn('HSL', numVal(0), numVal(240), numVal(120))).toEqual(strVal('#FF0000'));
    expect(evalFn('HSL', numVal(80), numVal(240), numVal(120))).toEqual(strVal('#00FF00'));
    expect(evalFn('HSL', numVal(160), numVal(240), numVal(120))).toEqual(strVal('#0000FF'));
    expect(evalFn('HSL', numVal(0), numVal(0), numVal(240))).toEqual(strVal('#FFFFFF'));
    expect(evalFn('HSL', numVal(0), numVal(0), numVal(0))).toEqual(strVal('#000000'));

    expect(evalFn('RED', strVal('#2B579A'))).toEqual(numVal(43));
    expect(evalFn('GREEN', strVal('#2B579A'))).toEqual(numVal(87));
    expect(evalFn('BLUE', strVal('#2B579A'))).toEqual(numVal(154));
    expect(evalFn('HUE', strVal('#00FF00'))).toEqual(numVal(80));
    expect(evalFn('SAT', strVal('#00FF00'))).toEqual(numVal(240));
    expect(evalFn('LUM', strVal('#00FF00'))).toEqual(numVal(120));
    expect(evalFn('RED', strVal('not-a-color'))).toEqual(errVal('#VALUE!'));
  });

  it('evaluates TINT and SHADE in both 0..240 and -1..1 scales', () => {
    expect(evalFn('TINT', strVal('#0000FF'), numVal(0.5))).toEqual(strVal('#8080FF'));
    expect(evalFn('TINT', strVal('#0000FF'), numVal(120))).toEqual(strVal('#8080FF'));
    expect(evalFn('TINT', strVal('#0000FF'), numVal(0))).toEqual(strVal('#0000FF'));
    expect(evalFn('TINT', strVal('#0000FF'), numVal(240))).toEqual(strVal('#FFFFFF'));

    expect(evalFn('SHADE', strVal('#0000FF'), numVal(0.5))).toEqual(strVal('#000080'));
    expect(evalFn('SHADE', strVal('#0000FF'), numVal(120))).toEqual(strVal('#000080'));
    expect(evalFn('SHADE', strVal('#0000FF'), numVal(240))).toEqual(strVal('#000000'));
  });

  it('evaluates THEMEVAL via context and fallback', () => {
    const themeVal = vi.fn((key: string) =>
      key === 'AccentColor1' ? strVal('#4472C4') : undefined,
    );
    expect(
      evaluateBuiltinFunction('THEMEVAL', [strVal('AccentColor1'), strVal('#000000')], { themeVal }),
    ).toEqual(strVal('#4472C4'));
    expect(
      evaluateBuiltinFunction('THEMEVAL', [strVal('Missing'), strVal('#123456')], { themeVal }),
    ).toEqual(strVal('#123456'));
    expect(evaluateBuiltinFunction('THEMEVAL', [strVal('Missing')])).toEqual(emptyVal());
  });
});

describe('Coordinate & Glue functions', () => {
  it('evaluates PNT, PNTX, PNTY, PAR, LOC, GRAVITY, WALKGLUE, RUNADDON', () => {
    const p = evalFn('PNT', numVal(2, 'IN'), numVal(5, 'IN'));
    expect(p).toEqual(pntVal(2, 5, 'IN'));
    expect(evalFn('PNTX', p)).toEqual(numVal(2, 'IN'));
    expect(evalFn('PNTY', p)).toEqual(numVal(5, 'IN'));
    expect(evalFn('PAR', p)).toEqual(p);
    expect(evalFn('LOC', p)).toEqual(p);
    expect(evalFn('PNTX', numVal(5))).toEqual(errVal('#VALUE!'));

    expect(evalFn('GRAVITY', numVal(0, 'RAD'), numVal(-Math.PI / 3, 'RAD'), numVal((2 * Math.PI) / 3, 'RAD'))).toEqual(
      numVal(0, 'RAD'),
    );
    expect(evalFn('GRAVITY', numVal(-Math.PI / 2, 'RAD'), numVal(-Math.PI / 3, 'RAD'), numVal((2 * Math.PI) / 3, 'RAD'))).toEqual(
      numVal(Math.PI, 'RAD'),
    );
    expect(evalFn('GRAVITY', numVal(-Math.PI / 2, 'RAD'), numVal(Math.PI / 3, 'RAD'), numVal((-2 * Math.PI) / 3, 'RAD'))).toEqual(
      numVal(0, 'RAD'),
    );
    expect(evalFn('WALKGLUE', numVal(1), numVal(2), numVal(0))).toEqual(numVal(0));
    expect(evalFn('RUNADDON', strVal('SomeAddon'))).toEqual(numVal(0));
  });

  it('evaluates LOCTOPAR and PARTOLOC with and without transformPoint context', () => {
    const p = pntVal(1, 2, 'IN');
    expect(evalFn('LOCTOPAR', p, strVal('Sheet.1'), strVal('ThePage'))).toEqual(p);

    const transformPoint = vi.fn(
      (x: number, y: number, _src: string, _dst: string, mode: 'loctopar' | 'partoloc') =>
        mode === 'loctopar' ? { x: x + 10, y: y + 20 } : { x: x - 10, y: y - 20 },
    );
    expect(
      evaluateBuiltinFunction(
        'LOCTOPAR',
        [p, strVal('Sheet.1'), strVal('ThePage')],
        { transformPoint },
      ),
    ).toEqual(pntVal(11, 22, 'IN'));
    expect(
      evaluateBuiltinFunction(
        'PARTOLOC',
        [pntVal(11, 22, 'IN'), strVal('ThePage'), strVal('Sheet.1')],
        { transformPoint },
      ),
    ).toEqual(p);
    expect(transformPoint).toHaveBeenCalledTimes(2);
  });
});

describe('Date & Time functions', () => {
  it('evaluates NOW, DATE, DATETIME, YEAR, MONTH, DAY', () => {
    const fixed = new Date(Date.UTC(2026, 11, 22, 12, 0, 0));
    const nowVal = evaluateBuiltinFunction('NOW', [], { now: () => fixed });
    expect(nowVal.kind).toBe('number');
    if (nowVal.kind === 'number') {
      expect(nowVal.unit).toBe('DATE');
      expect(nowVal.value).toBeCloseTo(dateToVisioSerial(fixed), 6);
    }

    const d = evalFn('DATE', numVal(2026), numVal(12), numVal(22));
    expect(d.kind).toBe('number');
    if (d.kind === 'number') {
      expect(d.unit).toBe('DATE');
      expect(evalFn('YEAR', d)).toEqual(numVal(2026));
      expect(evalFn('MONTH', d)).toEqual(numVal(12));
      expect(evalFn('DAY', d)).toEqual(numVal(22));
    }

    const dt = evalFn('DATETIME', strVal('2025-07-04'));
    expect(dt.kind).toBe('number');
    expect(evalFn('YEAR', dt)).toEqual(numVal(2025));
    expect(evalFn('MONTH', dt)).toEqual(numVal(7));
    expect(evalFn('DAY', dt)).toEqual(numVal(4));
    expect(evalFn('DATETIME', strVal('not-a-date'))).toEqual(errVal('#VALUE!'));
  });
});

describe('Error propagation', () => {
  it('propagates errors through standard functions', () => {
    const err = errVal('#REF!');
    expect(evalFn('ABS', err)).toEqual(err);
    expect(evalFn('SUM', numVal(1), err, numVal(3))).toEqual(err);
    expect(evalFn('UPPER', err)).toEqual(err);
    expect(evalFn('CONCAT', strVal('a'), err)).toEqual(err);
    expect(evalFn('RGB', err, numVal(0), numVal(0))).toEqual(err);
    expect(evalFn('PNT', numVal(1), err)).toEqual(err);
    expect(evalFn('YEAR', err)).toEqual(err);
  });
});
