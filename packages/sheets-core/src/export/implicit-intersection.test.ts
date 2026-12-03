import { withImplicitIntersection, withoutImplicitIntersection } from './xlsx-formulas';
import { rangeOperands } from './implicit-intersection';
import { MAX_FORMULA_LENGTH } from '../formula-parser/parser';

// Where the legacy rule puts `@` (S8b): a range given to a parameter that takes one value, and a range operand in a value context anywhere inside a
// call, are intersected with the formula's row or column; a range a function takes whole, and anything inside an array parameter, are not. The
// classes of the parameters are in arg-classes.ts (sources in its header); the expected texts below are written from that rule, not from the code.

describe('withImplicitIntersection: a call\'s arguments', () => {
  const table: Array<[string, string]> = [
    // a parameter that takes a value
    ['LEN(A1:A3)', 'LEN(@A1:A3)'],
    ['ABS(A1:A3)', 'ABS(@A1:A3)'],
    ['ROUND(A1:A3,0)', 'ROUND(@A1:A3,0)'],
    ['ROUND(A1,A1:A3)', 'ROUND(A1,@A1:A3)'],
    ['ISNUMBER(A1:A3)', 'ISNUMBER(@A1:A3)'],
    ['CONCATENATE(A1:A3,B1:B3)', 'CONCATENATE(@A1:A3,@B1:B3)'],
    ['LEN(A1:A3)&LEN(B1:B3)', 'LEN(@A1:A3)&LEN(@B1:B3)'],
    ['-LEN(A1:A3)', '-LEN(@A1:A3)'],
    ['LEN(Sheet2!A1:A3)', 'LEN(@Sheet2!A1:A3)'],
    ["LEN('My Sheet'!A:A)", "LEN(@'My Sheet'!A:A)"],
    ['LEN(1:1)', 'LEN(@1:1)'],
    ['LEN($A$1:$A$3)', 'LEN(@$A$1:$A$3)'],
    ['LEN( A1:A3 )', 'LEN( @A1:A3 )'],
    // comparison and arithmetic inside an argument
    ['IF(A1:A3>1,1,0)', 'IF(@A1:A3>1,1,0)'],
    ['IF(A1:A3*2>1,1,0)', 'IF(@A1:A3*2>1,1,0)'],
    ['IF(A1:A3=B1:B3,1,0)', 'IF(@A1:A3=@B1:B3,1,0)'],
    ['IF(NOT(A1:A3>1),1,0)', 'IF(NOT(@A1:A3>1),1,0)'],
    ['ABS(A1:A3-B1:B3)', 'ABS(@A1:A3-@B1:B3)'],
    ['ABS(-A1:A3)', 'ABS(-@A1:A3)'],
    ['ABS(A1:A3%)', 'ABS(@A1:A3%)'],
    ['ABS((A1:A3))', 'ABS((@A1:A3))'],
    ['ABS(((A1:A3)*2))', 'ABS(((@A1:A3)*2))'],
    ['SUM(ABS(A1:A3))', 'SUM(ABS(@A1:A3))'],
    // a parameter that reads a reference: a bare range passes, an expression over it is worked out for one value
    ['SUM(A1:A3)', 'SUM(A1:A3)'],
    ['SUM(A1:A3,B1:B3)', 'SUM(A1:A3,B1:B3)'],
    ['SUM((A1:A3))', 'SUM((A1:A3))'],
    ['SUM(A1:A3)*2', 'SUM(A1:A3)*2'],
    ['SUM(A1:A3)+A1:A3', 'SUM(A1:A3)+@A1:A3'],
    ['SUM(A1:A3*2)', 'SUM(@A1:A3*2)'],
    ['SUM(A1:A3+B1:B3)', 'SUM(@A1:A3+@B1:B3)'],
    ['SUM(IF(A1:A3>1,1,0))', 'SUM(IF(@A1:A3>1,1,0))'],
    ['AND(A1:A3>1)', 'AND(@A1:A3>1)'],
    ['AND(A1:A3)', 'AND(A1:A3)'],
    ['COUNTIF(A1:A3,">1")', 'COUNTIF(A1:A3,">1")'],
    ['COUNTIF(A1:A3,B1:B3)', 'COUNTIF(A1:A3,@B1:B3)'],
    ['SUMIFS(A1:A3,B1:B3,">1",C1:C3,2)', 'SUMIFS(A1:A3,B1:B3,">1",C1:C3,2)'],
    ['SUMIFS(A1:A3,B1:B3,C1:C3)', 'SUMIFS(A1:A3,B1:B3,@C1:C3)'],
    ['SUMIFS(A1:A3,B1:B3,">1",C1:C3,D1:D3)', 'SUMIFS(A1:A3,B1:B3,">1",C1:C3,@D1:D3)'],
    ['MATCH(1,A1:A3,0)', 'MATCH(1,A1:A3,0)'],
    ['MATCH(A1:A3,B1:B3,0)', 'MATCH(@A1:A3,B1:B3,0)'],
    ['MATCH(1,(A1:A3=1)*(B1:B3=2),0)', 'MATCH(1,(@A1:A3=1)*(@B1:B3=2),0)'],
    ['VLOOKUP(A1:A3,B1:C3,2,FALSE)', 'VLOOKUP(@A1:A3,B1:C3,2,FALSE)'],
    ['VLOOKUP(1,B1:C3,2,FALSE)', 'VLOOKUP(1,B1:C3,2,FALSE)'],
    ['LARGE(A1:A3,B1:B3)', 'LARGE(A1:A3,@B1:B3)'],
    ['LARGE(IF(A1:A3>1,A1:A3),1)', 'LARGE(IF(@A1:A3>1,A1:A3),1)'],
    ['SUBTOTAL(9,A1:A3)', 'SUBTOTAL(9,A1:A3)'],
    ['SUBTOTAL(A1:A3,B1:B3)', 'SUBTOTAL(@A1:A3,B1:B3)'],
    // an array parameter works out everything inside it as an array
    ['SUMPRODUCT(A1:A3*B1:B3)', 'SUMPRODUCT(A1:A3*B1:B3)'],
    ['SUMPRODUCT(A1:A3,B1:B3)', 'SUMPRODUCT(A1:A3,B1:B3)'],
    ['SUMPRODUCT(IF(A1:A3>1,1,0))', 'SUMPRODUCT(IF(A1:A3>1,1,0))'],
    ['SUMPRODUCT(ABS(A1:A3))', 'SUMPRODUCT(ABS(A1:A3))'],
    ['SUMPRODUCT((A1:A3>1)*(B1:B3<3),C1:C3)', 'SUMPRODUCT((A1:A3>1)*(B1:B3<3),C1:C3)'],
    ['INDEX(A1:A3*2,2)', 'INDEX(A1:A3*2,2)'],
    ['INDEX(A1:A3,B1:B3)', 'INDEX(A1:A3,@B1:B3)'],
    ['LOOKUP(2,1/(A1:A3<>""),B1:B3)', 'LOOKUP(2,1/(A1:A3<>""),B1:B3)'],
    ['LOOKUP(A1:A3,B1:B3,C1:C3)', 'LOOKUP(@A1:A3,B1:B3,C1:C3)'],
    ['CORREL(A1:A3,B1:B3)', 'CORREL(A1:A3,B1:B3)'],
    ['A1+SUMPRODUCT(A1:A3)+B1:B3', 'A1+SUMPRODUCT(A1:A3)+@B1:B3'],
    // a value passed through as the result of the call takes the class of the call's own place
    ['IF(TRUE,A1:A3,0)', 'IF(TRUE,@A1:A3,0)'],
    ['IF(TRUE,A1:A3,B1:B3)', 'IF(TRUE,@A1:A3,@B1:B3)'],
    ['IFERROR(A1:A3,0)', 'IFERROR(@A1:A3,0)'],
    // the second argument of IFERROR and IFNA is `RO` in LibreOffice's table (xlformula.cxx:403, :553): a reference taken whole, so a bare range stays and an expression over it is intersected
    ['IFERROR(0,A1:A3)', 'IFERROR(0,A1:A3)'],
    ['IFERROR(0,A1:A3*2)', 'IFERROR(0,@A1:A3*2)'],
    ['IFNA(0,A1:A3)', 'IFNA(0,A1:A3)'],
    ['IFNA(A1:A3,0)', 'IFNA(@A1:A3,0)'],
    ['SUM(IFERROR(A1:A3,0))', 'SUM(IFERROR(@A1:A3,0))'],
    ['SUM(IFERROR(0,A1:A3))', 'SUM(IFERROR(0,A1:A3))'],
    ['SUM(IFNA(A1:A3,0))', 'SUM(IFNA(@A1:A3,0))'],
    ['SUMPRODUCT(IFERROR(A1:A3,0))', 'SUMPRODUCT(IFERROR(A1:A3,0))'],
    ['CHOOSE(1,A1:A3,B1:B3)', 'CHOOSE(1,@A1:A3,@B1:B3)'],
    ['CHOOSE(A1:A3,B1:B3)', 'CHOOSE(@A1:A3,@B1:B3)'],
    ['LEN(IF(TRUE,A1:A3,0))', 'LEN(IF(TRUE,@A1:A3,0))'],
    ['SUM(IF(TRUE,A1:A3,0))', 'SUM(IF(TRUE,A1:A3,0))'],
    ['SUM(IF(TRUE,A1:A3*2,0))', 'SUM(IF(TRUE,@A1:A3*2,0))'],
    ['SUM((IF(TRUE,A1:A3,0)))', 'SUM((IF(TRUE,A1:A3,0)))'],
    ['SUM(IF(TRUE,A1:A3,0)+1)', 'SUM(IF(TRUE,@A1:A3,0)+1)'],
    ['SUMPRODUCT(IF(TRUE,A1:A3*2,0))', 'SUMPRODUCT(IF(TRUE,A1:A3*2,0))'],
    // functions LibreOffice's table does not settle (UNVERIFIED), and unknown ones, are left as they are
    ['XLOOKUP(A1:A3,B1:B3,C1:C3)', 'XLOOKUP(A1:A3,B1:B3,C1:C3)'],
    ['FILTER(A1:A3,B1:B3>1)', 'FILTER(A1:A3,B1:B3>1)'],
    ['CONCAT(A1:A3)', 'CONCAT(A1:A3)'],
    ['TEXTJOIN(",",TRUE,A1:A3)', 'TEXTJOIN(",",TRUE,A1:A3)'],
    ['NOSUCH(A1:A3)', 'NOSUCH(A1:A3)'],
    ['__proto__(A1:A3)', '__proto__(A1:A3)'],
    ['constructor(A1:A3)', 'constructor(A1:A3)'],
    ['toString(A1:A3)', 'toString(A1:A3)'],
    ['len(A1:A3)', 'len(@A1:A3)'],
    // arguments past what a function takes are not intersected
    ['LEN(A1,B1:B3)', 'LEN(A1,B1:B3)'],
    // a union inside a call, an array constant: skipped; the rest of the formula is still read
    ['SUM((A1:A2,C1))', 'SUM((A1:A2,C1))'],
    ['LEN(A1:A3)+SUM((A1:A2,C1:C2))', 'LEN(@A1:A3)+SUM((A1:A2,C1:C2))'],
    ['LEN(A1:A3)+SUM({1,2;3,4})', 'LEN(@A1:A3)+SUM({1,2;3,4})'],
    ['SUM({1,2},A1:A3)+B1:B3', 'SUM({1,2},A1:A3)+@B1:B3'],
    // one cell, a 3D reference, a spill reference, an intersection, a range of ranges, an empty argument
    ['LEN(A1:A1)', 'LEN(A1:A1)'],
    ['LEN(A1)', 'LEN(A1)'],
    ['LEN(Sheet1:Sheet3!A1:A3)', 'LEN(Sheet1:Sheet3!A1:A3)'],
    ['LEN(A1#)+B1:B3', 'LEN(A1#)+B1:B3'],
    ['LEN(A1:A3 B2:C2)', 'LEN(A1:A3 B2:C2)'],
    ['LEN(A1:A3:B2)', 'LEN(A1:A3:B2)'],
    ['ROUND(A1:A3,)', 'ROUND(@A1:A3,)'],
    ['INDEX(A1:A3,,2)', 'INDEX(A1:A3,,2)'],
    // text the tokenizer rejects, parentheses that do not match: unchanged
    ['LEN(A1:A3', 'LEN(A1:A3'],
    ['LEN(A1:A3))', 'LEN(A1:A3))'],
    [')LEN(A1:A3)', ')LEN(A1:A3)'],
    ['LEN(A1:A3)+"x', 'LEN(A1:A3)+"x'],
    ['LEN("A1:A3")', 'LEN("A1:A3")'],
    ['LEN(A1:A3),B1', 'LEN(A1:A3),B1'],
    // explicit already: the file knew what it meant
    ['LEN(@A1:A3)+B1:B3', 'LEN(@A1:A3)+B1:B3'],
  ];
  it.each(table)('%s -> %s', (input, expected) => {
    expect(withImplicitIntersection(input)).toBe(expected);
  });

  it('is idempotent', () => {
    for (const [, out] of table) expect(withImplicitIntersection(out)).toBe(out);
  });

  it('what the import puts, the export takes off again, wherever the rule put it', () => {
    for (const [input, out] of table) if (!input.startsWith('LEN(@')) expect(withoutImplicitIntersection(out)).toBe(input);
  });
});

describe('names that can be a range', () => {
  const multi = new Set(['COL', 'TOTAL_2']);
  const table: Array<[string, string]> = [
    ['ROUND(Col,0)', 'ROUND(@Col,0)'],
    ['col*2', '@col*2'],
    ['IF(Col>1,1,0)', 'IF(@Col>1,1,0)'],
    ['SUM(Col)', 'SUM(Col)'],
    ['SUM(Col*2)', 'SUM(@Col*2)'],
    ['SUMPRODUCT(Col*2)', 'SUMPRODUCT(Col*2)'],
    ['Sheet1!Col*2', '@Sheet1!Col*2'],
    ['LEN(Sheet1!Col)', 'LEN(@Sheet1!Col)'],
    ['Col(1)', 'Col(1)'],
    ['LEN(Other)', 'LEN(Other)'],
    ['LEN(Col)+Total_2', 'LEN(@Col)+@Total_2'],
  ];
  it.each(table)('%s -> %s', (input, expected) => {
    expect(withImplicitIntersection(input, multi)).toBe(expected);
    expect(withoutImplicitIntersection(expected, multi)).toBe(input);
  });
});

describe('withoutImplicitIntersection: the `@` that stays', () => {
  const table: Array<[string, string]> = [
    // where the rule would not intersect, the `@` means something (SINGLE on export)
    ['SUM(@A1:A3)', 'SUM(@A1:A3)'],
    ['SUMPRODUCT(@A1:A3*2)', 'SUMPRODUCT(@A1:A3*2)'],
    ['INDEX(@A1:A3,2)', 'INDEX(@A1:A3,2)'],
    ['SUM(IF(TRUE,@A1:A3,0))', 'SUM(IF(TRUE,@A1:A3,0))'],
    ['XLOOKUP(@A1:A3,B1:B3,C1:C3)', 'XLOOKUP(@A1:A3,B1:B3,C1:C3)'],
    // where it would, it goes
    ['LEN(@A1:A3)', 'LEN(A1:A3)'],
    ['SUM(@A1:A3*2)', 'SUM(A1:A3*2)'],
    ['SUM(@A1:A3)+@B1:B3', 'SUM(@A1:A3)+B1:B3'],
    ['@A1:A3*2+LEN(@B1:B3)', 'A1:A3*2+LEN(B1:B3)'],
    ['LEN(@A1:A3&"@A1:A3")', 'LEN(A1:A3&"@A1:A3")'],
    // not before a range at all
    ['LEN(@INDEX(A1:A3,2))', 'LEN(@INDEX(A1:A3,2))'],
    ['LEN(@A1)', 'LEN(@A1)'],
    ['LEN(@Name)', 'LEN(@Name)'],
    ['LEN(@A1#)', 'LEN(@A1#)'],
  ];
  it.each(table)('%s -> %s', (input, expected) => {
    expect(withoutImplicitIntersection(input)).toBe(expected);
  });
});

describe('hostile formulas', () => {
  it('a formula nested thousands deep is read by a loop, not recursion', () => {
    const depth = 1_800; // the longest formula the parser reads is 10,000 characters
    const groups = `${'('.repeat(depth)}A1:A3${')'.repeat(depth)}*2`;
    expect(withImplicitIntersection(groups)).toBe(`${'('.repeat(depth)}@A1:A3${')'.repeat(depth)}*2`);
    const calls = `${'ABS('.repeat(depth)}A1:A3${')'.repeat(depth)}`;
    expect(withImplicitIntersection(calls)).toBe(`${'ABS('.repeat(depth)}@A1:A3${')'.repeat(depth)}`);
    const sums = `${'SUM('.repeat(depth)}A1:A3${')'.repeat(depth)}`;
    expect(withImplicitIntersection(sums)).toBe(sums);
    expect(withoutImplicitIntersection(`${'ABS('.repeat(depth)}@A1:A3${')'.repeat(depth)}`)).toBe(calls);
  });

  it('many operands and many arguments are one pass', () => {
    const n = 1_400; // with its `@` each the longest formula that fits the limit
    const args = Array.from({ length: n }, () => 'A1:A3').join(',');
    expect(withImplicitIntersection(`LEN(${args})`)).toBe(`LEN(@A1:A3,${args.slice(6)})`);
    expect(withImplicitIntersection(`SUM(${args})`)).toBe(`SUM(${args})`);
    const sum = Array.from({ length: n }, () => 'A1:A3').join('+');
    expect(withImplicitIntersection(sum)).toBe(Array.from({ length: n }, () => '@A1:A3').join('+'));
  });

  it('a formula longer than the parser reads is left as it is, on import and on export', () => {
    const operands = (n: number, mark: string) => Array.from({ length: n }, () => `${mark}A1:A3`).join('+');
    const long = operands(2_000, ''); // 12,000 characters
    expect(long.length).toBeGreaterThan(MAX_FORMULA_LENGTH);
    expect(withImplicitIntersection(long)).toBe(long);
    expect(withoutImplicitIntersection(operands(2_000, '@'))).toBe(operands(2_000, '@'));
    expect(rangeOperands(long)).toBeUndefined();
    // the same formula cut to the limit is read
    const fits = operands(1_400, ''); // 8,399 characters
    expect(fits.length).toBeLessThanOrEqual(MAX_FORMULA_LENGTH);
    expect(withImplicitIntersection(fits)).toBe(operands(1_400, '@'));
    expect(withoutImplicitIntersection(operands(1_400, '@'))).toBe(fits);
  });

  it('an array constant is skipped to its end, closed or not', () => {
    expect(withImplicitIntersection('LEN({1,2,3)+A1:A3')).toBe('LEN({1,2,3)+A1:A3');
    expect(rangeOperands('{1,2;3,4}+A1:A3')).toEqual([{ pos: 10, explicit: false, intersect: true }]);
  });

  it('a formula with no colon and no name is not tokenized', () => {
    expect(rangeOperands('LEN(A1)')).toBeUndefined();
    expect(rangeOperands('LEN(A1)', new Set())).toBeUndefined();
  });
});
