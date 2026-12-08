// Operations: every change to the workbook as one JSON value (engine/src/ops.rs,
// docs/collaboration.md). The grid makes every edit as operations, so the same
// values can be sent to other people editing the document and applied there.

import type { Axis, Merge } from './engine';

/** [row, col, text]: an input ("" empties), a format code ("" General) or style JSON ("" default). */
export type CellText = [number, number, string];

export type Op = { v: 1 } & (
  | { op: 'set_cells'; sheet: number; cells: CellText[]; infer: boolean }
  | { op: 'set_formats'; sheet: number; cells: CellText[] }
  | { op: 'set_styles'; sheet: number; cells: CellText[] }
  | { op: 'insert' | 'delete'; sheet: number; axis: Axis; at: number; count: number }
  | { op: 'set_sizes'; sheet: number; axis: Axis; sizes: [number, number | null][] }
  | { op: 'set_hidden'; sheet: number; axis: Axis; lines: [number, boolean][] }
  | { op: 'set_default_size'; sheet: number; axis: Axis; size: number }
  | { op: 'merge'; sheet: number; area: Merge }
  | { op: 'unmerge'; sheet: number; areas: Merge[] }
  | { op: 'set_merges'; sheet: number; merges: Merge[] }
  | { op: 'set_frozen'; sheet: number; rows: number; cols: number }
  | { op: 'add_sheet'; id: number; name: string }
  | { op: 'rename_sheet'; id: number; from: string; name: string }
  | { op: 'delete_sheet'; id: number; name: string }
  | { op: 'move_sheet'; id: number; to: number }
  | { op: 'restore_sheets'; sheets: [number, string][] }
  | { op: 'restore_log'; log: [number, Axis, 'insert' | 'delete', number, number][] }
  // Kinds added by later features (conditional formats, validation, charts…)
  // pass through as they are: the engine checks them.
  | { op: string; [field: string]: unknown }
);

/** Shorthand for building an operation. */
export const op = <T extends Omit<Op, 'v'>>(o: T): Op => ({ v: 1, ...o }) as Op;

/** Sheet operations wait for the server's answer when editing together (see `Op::optimistic`). */
export const optimistic = (o: Op) => !['add_sheet', 'rename_sheet', 'delete_sheet', 'move_sheet', 'restore_sheets', 'restore_log'].includes(o.op);

/**
 * Where a cell is after someone else's insert or delete on its sheet, so a
 * selected cell stays on the same content: 3 rows inserted above row 10 move
 * it to row 13. A cell inside a deleted block lands on the first line after
 * the block (now at `at`), as Excel's selection does after a delete.
 */
export function movedBy(o: Op, sheet: number, pos: { r: number; c: number }): { r: number; c: number } {
  if ((o.op !== 'insert' && o.op !== 'delete') || o.sheet !== sheet) return pos;
  const { axis, at, count } = o as Extract<Op, { op: 'insert' }>;
  const key = axis === 'rows' ? 'r' : 'c';
  const v = pos[key];
  let to = v;
  if (o.op === 'insert') to = v >= at ? v + count : v;
  else if (v >= at + count) to = v - count;
  else if (v >= at) to = at;
  return { ...pos, [key]: to };
}
