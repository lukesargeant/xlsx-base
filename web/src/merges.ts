// Merged cells as the grid treats them, after Excel: a merged area acts as
// one cell for selection and movement, and its top-left cell holds its value.
// Pure functions over a sheet's merge list, so they can be unit tested
// (src/merges.test.ts).

import type { Merge } from './engine';

export type Pos = { r: number; c: number };
export type Rect = { r0: number; c0: number; r1: number; c1: number };

const meets = (m: Merge, r: Rect) => m[0] <= r.r1 && r.r0 <= m[2] && m[1] <= r.c1 && r.c0 <= m[3];

/** The merged area covering a cell, if any. */
export function mergeAt(merges: Merge[], r: number, c: number): Merge | null {
  for (const m of merges) if (r >= m[0] && r <= m[2] && c >= m[1] && c <= m[3]) return m;
  return null;
}

/** The area a cell stands for: its merge, or just itself. */
export function cellRect(merges: Merge[], p: Pos): Rect {
  const m = mergeAt(merges, p.r, p.c);
  return m ? { r0: m[0], c0: m[1], r1: m[2], c1: m[3] } : { r0: p.r, c0: p.c, r1: p.r, c1: p.c };
}

/** The cell that holds a merged area's value (its top-left), or the cell itself. */
export function home(merges: Merge[], p: Pos): Pos {
  const m = mergeAt(merges, p.r, p.c);
  return m ? { r: m[0], c: m[1] } : p;
}

/**
 * A selection grown until no merged area lies partly outside it, as Excel
 * grows one: taking in a merge can reach another, so repeat until settled.
 */
export function expand(rect: Rect, merges: Merge[]): Rect {
  const s = { ...rect };
  for (let grew = true; grew; ) {
    grew = false;
    for (const m of merges) {
      if (!meets(m, s)) continue;
      if (m[0] < s.r0 || m[1] < s.c0 || m[2] > s.r1 || m[3] > s.c1) {
        s.r0 = Math.min(s.r0, m[0]);
        s.c0 = Math.min(s.c0, m[1]);
        s.r1 = Math.max(s.r1, m[2]);
        s.c1 = Math.max(s.c1, m[3]);
        grew = true;
      }
    }
  }
  return s;
}

/** Merged areas sharing a cell with a rectangle (those to draw in view, say). */
export function within(merges: Merge[], r: Rect): Merge[] {
  return merges.filter((m) => meets(m, r));
}

/**
 * Where an arrow key steps from: the far edge of the merge the cell is in,
 * in the direction of travel, so one press leaves the merge, as in Excel.
 * The other coordinate stays the cell's own.
 */
export function stepOrigin(merges: Merge[], p: Pos, dr: number, dc: number): Pos {
  const m = cellRect(merges, p);
  return {
    r: dr > 0 ? m.r1 : dr < 0 ? m.r0 : p.r,
    c: dc > 0 ? m.c1 : dc < 0 ? m.c0 : p.c,
  };
}
