import { describe, expect, it } from 'vitest';
import { movedBy, op } from './ops';

describe('movedBy', () => {
  const ins = (axis: 'rows' | 'cols', at: number, count: number) => op({ op: 'insert', sheet: 0, axis, at, count });
  const del = (axis: 'rows' | 'cols', at: number, count: number) => op({ op: 'delete', sheet: 0, axis, at, count });
  it('follows rows inserted above and columns to the left', () => {
    expect(movedBy(ins('rows', 2, 3), 0, { r: 9, c: 1 })).toEqual({ r: 12, c: 1 });
    expect(movedBy(ins('rows', 9, 1), 0, { r: 9, c: 1 })).toEqual({ r: 10, c: 1 });
    expect(movedBy(ins('cols', 0, 2), 0, { r: 9, c: 1 })).toEqual({ r: 9, c: 3 });
  });
  it('stays put for edits below, to the right, or on another sheet', () => {
    expect(movedBy(ins('rows', 10, 3), 0, { r: 9, c: 1 })).toEqual({ r: 9, c: 1 });
    expect(movedBy(ins('rows', 0, 3), 1, { r: 9, c: 1 })).toEqual({ r: 9, c: 1 });
    expect(movedBy(op({ op: 'set_cells', sheet: 0, cells: [] }), 0, { r: 9, c: 1 })).toEqual({ r: 9, c: 1 });
  });
  it('moves up past deleted rows, and onto the next line when its own is deleted', () => {
    expect(movedBy(del('rows', 2, 3), 0, { r: 9, c: 1 })).toEqual({ r: 6, c: 1 });
    expect(movedBy(del('rows', 8, 3), 0, { r: 9, c: 1 })).toEqual({ r: 8, c: 1 });
    expect(movedBy(del('cols', 0, 1), 0, { r: 9, c: 1 })).toEqual({ r: 9, c: 0 });
  });
});
