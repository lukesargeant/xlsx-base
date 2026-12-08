import { describe, expect, it } from 'vitest';
import { cellRect, expand, home, mergeAt, stepOrigin, within } from './merges';
import type { Merge } from './engine';

// B2:C3, a title across A1:D1, and E5:F5.
const merges: Merge[] = [
  [1, 1, 2, 2],
  [0, 0, 0, 3],
  [4, 4, 4, 5],
];

describe('merged cells', () => {
  it('finds the merge covering a cell', () => {
    expect(mergeAt(merges, 2, 2)).toEqual([1, 1, 2, 2]);
    expect(mergeAt(merges, 0, 3)).toEqual([0, 0, 0, 3]);
    expect(mergeAt(merges, 3, 3)).toBeNull();
  });

  it('treats a merged area as one cell whose value is at the top left', () => {
    expect(home(merges, { r: 2, c: 2 })).toEqual({ r: 1, c: 1 });
    expect(home(merges, { r: 3, c: 3 })).toEqual({ r: 3, c: 3 });
    expect(cellRect(merges, { r: 0, c: 2 })).toEqual({ r0: 0, c0: 0, r1: 0, c1: 3 });
    expect(cellRect(merges, { r: 7, c: 7 })).toEqual({ r0: 7, c0: 7, r1: 7, c1: 7 });
  });

  it('grows a selection to take in every merge it touches, repeatedly', () => {
    // C3 alone is inside B2:C3.
    expect(expand({ r0: 2, c0: 2, r1: 2, c1: 2 }, merges)).toEqual({ r0: 1, c0: 1, r1: 2, c1: 2 });
    // C2:C3 reaches B2:C3, which reaches nothing else; B1:B2 reaches the title too.
    expect(expand({ r0: 0, c0: 1, r1: 1, c1: 1 }, merges)).toEqual({ r0: 0, c0: 0, r1: 2, c1: 3 });
    // Chains: a merge taken in can reach another.
    const chain: Merge[] = [
      [0, 0, 1, 1],
      [1, 1, 3, 1],
      [3, 1, 3, 4],
    ];
    expect(expand({ r0: 0, c0: 0, r1: 0, c1: 0 }, chain)).toEqual({ r0: 0, c0: 0, r1: 3, c1: 4 });
    expect(expand({ r0: 6, c0: 6, r1: 8, c1: 8 }, merges)).toEqual({ r0: 6, c0: 6, r1: 8, c1: 8 });
  });

  it('lists the merges in view', () => {
    expect(within(merges, { r0: 2, c0: 0, r1: 10, c1: 4 })).toEqual([
      [1, 1, 2, 2],
      [4, 4, 4, 5],
    ]);
  });

  it('steps out of a merge from its far edge, keeping the other coordinate', () => {
    expect(stepOrigin(merges, { r: 1, c: 1 }, 0, 1)).toEqual({ r: 1, c: 2 });
    expect(stepOrigin(merges, { r: 1, c: 1 }, 1, 0)).toEqual({ r: 2, c: 1 });
    expect(stepOrigin(merges, { r: 2, c: 2 }, -1, 0)).toEqual({ r: 1, c: 2 });
    expect(stepOrigin(merges, { r: 5, c: 5 }, 1, 0)).toEqual({ r: 5, c: 5 });
  });
});
