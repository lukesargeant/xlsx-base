import { describe, expect, it } from 'vitest';
import { spillSpan } from './spill';

const cols = (...w: number[]) => (i: number) => w[i] ?? 64;

describe('text running on into empty cells', () => {
  it('stays in its own cell when it fits, whatever is empty beside it', () => {
    expect(spillSpan(40, cols(64, 64, 64), 50)).toBe(1);
    expect(spillSpan(54, cols(64), 50)).toBe(1);
  });

  it('takes just the neighbours it reaches into', () => {
    expect(spillSpan(55, cols(64, 64, 64), 50)).toBe(2);
    expect(spillSpan(118, cols(64, 64, 64), 50)).toBe(2);
    expect(spillSpan(119, cols(64, 64, 64), 50)).toBe(3);
    // A narrow neighbour gives less room.
    expect(spillSpan(80, cols(64, 20, 64), 50)).toBe(3);
  });

  it('stops at the first cell that holds something, or the edge of the view', () => {
    expect(spillSpan(1000, cols(64, 64, 64), 3)).toBe(3);
    expect(spillSpan(1000, cols(64), 1)).toBe(1);
  });

  it('skips hidden (zero-width) columns without stopping', () => {
    expect(spillSpan(100, cols(64, 0, 64), 50)).toBe(3);
  });
});
