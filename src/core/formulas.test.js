import { describe, it, expect } from 'vitest';
import { shiftFormulaRows, rewriteFormulaRows } from './formulas.js';

const affected = new Set(['emp a', 'ref']);
const shift = (f, own = 'Emp A') => shiftFormulaRows(f, { at: 10, count: 3, ownSheet: own, affected });

describe('shiftFormulaRows', () => {
  it('moves refs at or below the insert row', () => {
    expect(shift('M20/C20')).toBe('M23/C23');
    expect(shift('A10+A9')).toBe('A13+A9');
  });
  it('keeps $ markers and shifts absolute rows too', () => {
    expect(shift('$B$12*B$2')).toBe('$B$15*B$2');
  });
  it('grows ranges that span the insert', () => {
    expect(shift('SUM(B5:B15)')).toBe('SUM(B5:B18)');
  });
  it('respects sheet names, quoted and unquoted', () => {
    expect(shift("'Emp A'!B12+Other!B12")).toBe("'Emp A'!B15+Other!B12");
    expect(shift('REF!B11:C12')).toBe('REF!B14:C15');
    expect(shift('B12', 'Other')).toBe('B12');
  });
  it('uses the first sheet for the second half of a range', () => {
    expect(shift('SUM(Other!A11:A12)')).toBe('SUM(Other!A11:A12)');
  });
  it('ignores function names, strings and numbers', () => {
    expect(shift('LOG10(B12)&"A12"')).toBe('LOG10(B15)&"A12"');
    expect(shift('1E10+B12')).toBe('1E10+B15');
  });
});

describe('rewriteFormulaRows (reorder)', () => {
  // Rows 2-5 move to 6-9, rows 6-9 move to 2-5 (two blocks swapped).
  const mapRow = (r) => (r >= 2 && r <= 5 ? r + 4 : r >= 6 && r <= 9 ? r - 4 : r);
  const block = (r) => (r >= 2 && r <= 5 ? 'a' : r >= 6 && r <= 9 ? 'b' : null);
  const mapRange = (a, b) => (block(a) && block(a) === block(b) ? [mapRow(a), mapRow(b)] : null);
  const go = (f, own = 'Emp A') => rewriteFormulaRows(f, { ownSheet: own, affected, mapRow, mapRange });

  it('moves single cells with their block', () => {
    expect(go('B3/B7+B12')).toBe('B7/B3+B12');
    expect(go("'Emp A'!$C$8")).toBe("'Emp A'!$C$4");
  });
  it('moves a range inside one block', () => {
    expect(go('SUM(B2:B5)')).toBe('SUM(B6:B9)');
  });
  it('leaves a range across blocks as it is', () => {
    expect(go('SUM(B2:B9)')).toBe('SUM(B2:B9)');
    expect(go('SUM(B4:B7)')).toBe('SUM(B4:B7)');
  });
  it('ignores sheets that did not move', () => {
    expect(go('B3', 'Other')).toBe('B3');
  });
});
