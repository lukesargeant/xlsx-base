// Thin wrapper over the Rust engine's WebAssembly exports (see engine/src/ffi.rs).

import type { ChartObject } from './chartTypes';

import type { Op } from './ops';
import type { PivotModel } from './pivotModel';

export type Kind = '' | 'n' | 't' | 'b' | 'e';
export interface Change {
  /** Sheet id. */
  s: number;
  r: number;
  c: number;
  /** What the cell shows. */
  d: string;
  k: Kind;
  /** A color the number format names, such as "red", or "". */
  color: string;
}
export interface Entry {
  r: number;
  c: number;
  input: string;
}

interface Exports {
  memory: WebAssembly.Memory;
  xlsx_base_alloc(len: number): number;
  xlsx_base_dealloc(ptr: number, len: number): void;
  set_cells(sheet: number, ptr: number, len: number, infer: number): number;
  set_formats(sheet: number, ptr: number, len: number): number;
  get_format(sheet: number, row: number, col: number): number;
  get_input(sheet: number, row: number, col: number): number;
  sheets(): number;
  add_sheet(ptr: number, len: number): number;
  rename_sheet(id: number, ptr: number, len: number): number;
  delete_sheet(id: number): number;
  move_sheet(id: number, to: number): number;
  restore_sheets(ptr: number, len: number): void;
  shift(ptr: number, len: number, drow: number, dcol: number): number;
  out_ptr(): number;
  out_len(): number;
  reset(): void;
  import_xlsx(ptr: number, len: number): number;
  set_source(ptr: number, len: number): number;
  get_note(sheet: number, row: number, col: number): number;
  set_short_date(ptr: number, len: number): number;
  clear_source(): void;
  set_clock(serial: number): number;
  default_font(): number;
  sort_order(sheet: number, r0: number, r1: number, col: number, descending: number): number;
  selection_stats(sheet: number, r0: number, c0: number, r1: number, c1: number): number;
  export_xlsx(): number;
  restructure(sheet: number, axis: number, at: number, count: number, insert: number): number;
  set_styles(sheet: number, ptr: number, len: number): number;
  get_style(sheet: number, row: number, col: number): number;
  structure_log(): number;
  restore_structure_log(ptr: number, len: number): void;
  lines(sheet: number): number;
  set_sizes(sheet: number, axis: number, ptr: number, len: number): void;
  set_hidden(sheet: number, axis: number, ptr: number, len: number): void;
  set_default_size(sheet: number, axis: number, size: number): void;
  sheet_view(sheet: number): number;
  set_merges(sheet: number, ptr: number, len: number): void;
  merge_cells(sheet: number, r0: number, c0: number, r1: number, c1: number): number;
  unmerge_cells(sheet: number, r0: number, c0: number, r1: number, c1: number): number;
  set_frozen(sheet: number, rows: number, cols: number): void;
  apply_ops(ptr: number, len: number, settle: number): number;
  get_cond_formats(sheet: number): number;
  set_cond_formats(sheet: number, ptr: number, len: number): number;
  cond_looks(sheet: number, r0: number, c0: number, r1: number, c1: number, today: number): number;
  rebase_ops(ptr: number, len: number): number;
  snapshot_ops(): number;
  charts(sheet: number): number;
  sheet_cells(sheet: number): number;
  next_sheet(): number;
  reserve_sheet_ids(next: number): void;
  pivots(): number;
  restore_pivots(ptr: number, len: number): number;
  new_pivot(sheet: number, row: number, col: number, srcSheet: number, r0: number, c0: number, r1: number, c1: number): number;
  pivot_labels(sheet: number, ptr: number, len: number): number;
  current_region(sheet: number, row: number, col: number): number;
}

export type Axis = 'rows' | 'cols';

/** A conditional formatting rule as the engine's JSON (engine/src/cf.rs): `sqref`, `type`, and per-type fields. */
export type CondRule = { sqref: string; type: string; f?: string[]; fmt?: CondFmt; stop?: boolean; x14?: boolean; [field: string]: unknown };
/** A rule's format: font flags (1 on, 0 off), colours, number format, borders as "style #RRGGBB". */
export type CondFmt = { b?: 0 | 1; i?: 0 | 1; u?: 0 | 1; s?: 0 | 1; color?: string; fill?: string; nf?: string; bl?: string; br?: string; bt?: string; bb?: string };
/** What conditional formats do to one cell. */
export type CondLook = {
  fmt?: CondFmt;
  /** The value through the format's number format. */
  d?: string;
  bar?: { from: number; to: number; color: string; neg?: boolean; axis?: number; axisColor?: string; gradient: boolean; border?: string };
  icon?: [string, number];
  hide?: boolean;
};
/** Sizes along one axis: column widths in Excel's units (characters of the default font, plus padding), row heights in points. */
export type AxisLines = { default: number; runs: [number, number, number][]; hidden: number[] };
export type Lines = { rows: AxisLines; cols: AxisLines };

/** Pixels for a row height in points (96 dpi). */
export const pxForHeight = (pt: number) => Math.round((pt * 4) / 3);
/** The height in points that shows as `px` pixels. */
export const heightForPx = (px: number) => (px * 3) / 4;

/** Pixels for a width in Excel's units, as Excel computes it for Calibri 11 (a 7-pixel digit). */
export const pxForWidth = (w: number) => Math.floor(((256 * w + 18) / 256) * 7);
/** The width, in Excel's units, that shows as `px` pixels. */
export const widthForPx = (px: number) => Math.floor((px * 256) / 7) / 256;

/** A merged area: [first row, first col, last row, last col], zero-based. */
export type Merge = [number, number, number, number];
/** A sheet's merged areas and its frozen pane ([rows, cols] pinned at the top and left; [0, 0] for none). */
export type SheetView = { merges: Merge[]; frozen: [number, number] };

/** A row or column insert or delete: [sheet, axis (0 rows, 1 columns), at, count, insert (0 or 1)]. */
export type StructEdit = [number, 0 | 1, number, number, 0 | 1];

/** [id, name] in tab order. */
export type SheetList = [number, string][];

export type Imported =
  | {
      ok: true;
      sheets: SheetList;
      cells: [number, number, number, string][];
      formats: [number, number, number, string][];
      /** [sheet, row, col, style JSON] for cells that aren't the default style. */
      styles: [number, number, number, string][];
      changes: Change[];
    }
  | { ok: false; error: string };

export type SelectionStats = { count: number; numbers: number; sum?: string; average?: string; min?: string; max?: string };

export type Result<T> = ({ ok: true } & T) | { ok: false; error: string };

export class Engine {
  private enc = new TextEncoder();
  private dec = new TextDecoder();

  private constructor(private x: Exports) {}

  static async load(url: string): Promise<Engine> {
    const { instance } = await WebAssembly.instantiateStreaming(fetch(url), {});
    return new Engine(instance.exports as unknown as Exports);
  }

  /** From a compiled module, where there's no fetch to stream it: the co-editing session, tests in Node. */
  static fromModule(module: WebAssembly.Module): Engine {
    return new Engine(new WebAssembly.Instance(module, {}).exports as unknown as Exports);
  }

  /**
   * Set cells and recalculate once. Returns every cell whose display may have
   * changed. `infer`: entries were typed, so `12%` or a date also sets a General cell's format.
   */
  set(sheet: number, entries: Entry[], infer = false): Change[] {
    this.withBytes(this.encode(entries), (p, n) => this.x.set_cells(sheet, p, n, infer ? 1 : 0));
    return this.changes();
  }

  /** Set number format codes (in `input`; "" is General). */
  setFormats(sheet: number, entries: Entry[]): Change[] {
    this.withBytes(this.encode(entries), (p, n) => this.x.set_formats(sheet, p, n));
    return this.changes();
  }

  /** The cell's number format code. */
  format(sheet: number, r: number, c: number): string {
    this.x.get_format(sheet, r, c);
    return this.out();
  }

  sheets(): SheetList {
    this.x.sheets();
    return JSON.parse(this.out()) as SheetList;
  }

  /** Add a sheet at the end; "" picks the next free "SheetN". */
  addSheet(name = ''): Result<{ id: number }> {
    const ok = this.withBytes(this.enc.encode(name), (p, n) => this.x.add_sheet(p, n));
    return ok ? { ok: true, id: Number(this.out()) } : { ok: false, error: this.out() };
  }

  /** Rename a sheet; formulas naming it are rewritten (returned as changes). */
  renameSheet(id: number, name: string): Result<{ changes: Change[] }> {
    const ok = this.withBytes(this.enc.encode(name), (p, n) => this.x.rename_sheet(id, p, n));
    return ok ? { ok: true, changes: this.changes() } : { ok: false, error: this.out() };
  }

  /** Delete a sheet; references to it elsewhere become #REF! (returned as changes). */
  deleteSheet(id: number): Result<{ changes: Change[] }> {
    return this.x.delete_sheet(id) ? { ok: true, changes: this.changes() } : { ok: false, error: this.out() };
  }

  moveSheet(id: number, to: number) {
    this.x.move_sheet(id, to);
  }

  /**
   * Start an empty workbook with exactly these sheets (ids kept), to restore a
   * saved state. `next` is the id the next added sheet gets, as saved: a
   * deleted sheet's id is never reused.
   */
  restoreSheets(sheets: SheetList, next?: number) {
    const entries = sheets.map(([id, name]) => ({ r: id, c: 0, input: name }));
    this.withBytes(this.encode(entries), (p, n) => this.x.restore_sheets(p, n));
    if (next !== undefined) this.x.reserve_sheet_ids(next);
  }

  /**
   * Insert or delete rows or columns. Returns every cell of that sheet as it
   * now is ([row, col, input, format]) and display changes on every sheet.
   */
  restructure(
    sheet: number,
    axis: 'rows' | 'cols',
    at: number,
    count: number,
    insert: boolean,
  ): Result<{ cells: [number, number, string, string, string][]; changes: Change[] }> {
    const ok = this.x.restructure(sheet, axis === 'rows' ? 0 : 1, at, count, insert ? 1 : 0);
    if (!ok) return { ok: false, error: this.out() };
    const data = JSON.parse(this.out());
    return { ok: true, cells: data.cells, changes: Engine.parseChanges(data.changes) };
  }

  /** Inserts and deletes since loading; saved with the cells so export still matches them to the file. */
  structureLog(): StructEdit[] {
    this.x.structure_log();
    return JSON.parse(this.out()) as StructEdit[];
  }

  restoreStructureLog(log: StructEdit[]) {
    const buf = new Uint8Array(log.length * 20);
    const view = new DataView(buf.buffer);
    log.forEach((e, i) => e.forEach((v, j) => view.setUint32(i * 20 + j * 4, v, true)));
    this.withBytes(buf, (p, n) => this.x.restore_structure_log(p, n));
  }

  /** Set cells' styles (font, fill, borders, alignment) as style JSON; '' or '{}' is the default. */
  setStyles(sheet: number, entries: Entry[]) {
    if (!this.withBytes(this.encode(entries), (p, n) => this.x.set_styles(sheet, p, n))) throw new Error(this.out());
  }

  /** A cell's style JSON ('{}' for the default). */
  style(sheet: number, r: number, c: number): string {
    this.x.get_style(sheet, r, c);
    return this.out();
  }

  /** A sheet's row heights, column widths and hidden lines. */
  lines(sheet: number): Lines {
    this.x.lines(sheet);
    return JSON.parse(this.out()) as Lines;
  }

  /** Set (column widths in Excel's units, row heights in points) or clear (null) sizes. */
  setSizes(sheet: number, axis: Axis, sizes: [number, number | null][]) {
    const entries = sizes.map(([i, v]) => ({ r: i, c: 0, input: v === null ? '' : String(v) }));
    this.withBytes(this.encode(entries), (p, n) => this.x.set_sizes(sheet, axis === 'rows' ? 0 : 1, p, n));
  }

  setHidden(sheet: number, axis: Axis, lines: [number, boolean][]) {
    const entries = lines.map(([i, h]) => ({ r: i, c: 0, input: h ? '1' : '0' }));
    this.withBytes(this.encode(entries), (p, n) => this.x.set_hidden(sheet, axis === 'rows' ? 0 : 1, p, n));
  }

  setDefaultSize(sheet: number, axis: Axis, size: number) {
    this.x.set_default_size(sheet, axis === 'rows' ? 0 : 1, size);
  }

  /** A sheet's merged areas and frozen pane. */
  sheetView(sheet: number): SheetView {
    this.x.sheet_view(sheet);
    return JSON.parse(this.out()) as SheetView;
  }

  /** Replace a sheet's merged areas (restoring a saved state, or undo). */
  setMerges(sheet: number, merges: Merge[]) {
    const buf = new Uint8Array(merges.length * 16);
    const view = new DataView(buf.buffer);
    merges.forEach((m, i) => m.forEach((v, j) => view.setUint32(i * 16 + j * 4, v, true)));
    this.withBytes(buf, (p, n) => this.x.set_merges(sheet, p, n));
  }

  /** Merge an area into one cell, replacing merges it overlaps. Contents are left to the caller. */
  merge(sheet: number, [r0, c0, r1, c1]: Merge): Result<object> {
    return this.x.merge_cells(sheet, r0, c0, r1, c1) ? { ok: true } : { ok: false, error: this.out() };
  }

  /** Unmerge every merged area touching an area; returns how many went. */
  unmerge(sheet: number, [r0, c0, r1, c1]: Merge): number {
    return this.x.unmerge_cells(sheet, r0, c0, r1, c1);
  }

  /** Freeze the top `rows` rows and left `cols` columns; 0, 0 unfreezes. */
  setFrozen(sheet: number, rows: number, cols: number) {
    this.x.set_frozen(sheet, rows, cols);
  }

  /**
   * Apply operations in order. `settle` for a local edit about to be shared:
   * the result's `ops` are what to send (inferred formats, sizes and rewritten
   * formulas written out). Otherwise they echo the input. On failure the
   * operations before the failing one stay applied.
   */
  applyOps(ops: Op[], settle: boolean): Result<{ ops: Op[]; changes: Change[] }> {
    const ok = this.withBytes(this.enc.encode(JSON.stringify(ops)), (p, n) => this.x.apply_ops(p, n, settle ? 1 : 0));
    if (!ok) return { ok: false, error: this.out() };
    const data = JSON.parse(this.out());
    return { ok: true, ops: data.ops, changes: Engine.parseChanges(data.cells) };
  }

  /**
   * The co-editing session applying a batch in its final order. `followup`:
   * `set_cells` with the formulas an insert or delete in the batch rewrote and
   * the batch didn't set itself (someone else typed them meanwhile, so the
   * sender couldn't settle them). The server sends them to everyone as a batch
   * of its own: moving references isn't the same in every order at the edges
   * of ranges, and this makes every copy take the server's text.
   */
  applyOpsAsServer(ops: Op[]): Result<{ followup: Op[] }> {
    const ok = this.withBytes(this.enc.encode(JSON.stringify(ops)), (p, n) => this.x.apply_ops(p, n, 2));
    if (!ok) return { ok: false, error: this.out() };
    return { ok: true, followup: JSON.parse(this.out()).followup };
  }

  /** `mine` adjusted to apply after `theirs`, and `theirs` after `mine` (see `ops::rebase`). */
  rebaseOps(mine: Op[], theirs: Op[]): Result<{ mine: Op[]; theirs: Op[] }> {
    const ok = this.withBytes(this.enc.encode(JSON.stringify({ mine, theirs })), (p, n) => this.x.rebase_ops(p, n));
    if (!ok) return { ok: false, error: this.out() };
    const data = JSON.parse(this.out());
    return { ok: true, mine: data.mine, theirs: data.theirs };
  }

  /** The workbook as operations that rebuild it from nothing. */
  /** A sheet's conditional formats (rule objects, see engine/src/cf.rs), highest priority first. */
  condFormats(sheet: number): CondRule[] {
    this.x.get_cond_formats(sheet);
    return JSON.parse(this.out()) as CondRule[];
  }

  /** Replace a sheet's conditional formats directly (restoring a saved sheet; edits go through operations). */
  setCondFormats(sheet: number, rules: CondRule[]): Result<object> {
    const ok = this.withBytes(this.enc.encode(JSON.stringify(rules)), (p, n) => this.x.set_cond_formats(sheet, p, n));
    return ok ? { ok: true } : { ok: false, error: this.out() };
  }

  /** How conditional formats change the cells of an area; `today` is the date serial for date rules. */
  condLooks(sheet: number, r0: number, c0: number, r1: number, c1: number, today: number): [number, number, CondLook][] {
    this.x.cond_looks(sheet, r0, c0, r1, c1, today);
    return JSON.parse(this.out()) as [number, number, CondLook][];
  }

  snapshotOps(): Op[] {
    this.x.snapshot_ops();
    return JSON.parse(this.out()) as Op[];
  }

  /** A sheet's charts and other drawing objects, with live series values (see charts.ts). */
  charts(sheet: number): ChartObject[] {
    this.x.charts(sheet);
    return JSON.parse(this.out()) as ChartObject[];
  }

  /** Every cell on a sheet with an input, format or style: [row, col, input, format, style JSON, display, kind, color]. */
  sheetCells(sheet: number): [number, number, string, string, string, string, Kind, string][] {
    this.x.sheet_cells(sheet);
    return JSON.parse(this.out());
  }

  /** The id and name the next added sheet gets. */
  nextSheet(): { id: number; name: string } {
    this.x.next_sheet();
    return JSON.parse(this.out());
  }

  /**
   * Call an export by name with whole-number arguments and, if `text` is
   * given, its UTF-8 bytes after them (pointer, length). Returns the call's
   * result and the output buffer as text. For features whose calls are
   * wrapped in their own module (validation.ts), so this file needn't list them.
   */
  call(name: string, args: number[] = [], text?: string): { ret: number; out: string } {
    const f = (this.x as unknown as Record<string, (...a: number[]) => number>)[name];
    if (typeof f !== 'function') throw new Error(`The engine has no ${name}`);
    const ret = text === undefined ? f(...args) : this.withBytes(this.enc.encode(text), (p, n) => f(...args, p, n));
    return { ret, out: this.out() };
  }

  private changes(): Change[] {
    return Engine.parseChanges(JSON.parse(this.out()));
  }

  private static parseChanges(rows: [number, number, number, string, Kind, string][]): Change[] {
    return rows.map(([s, r, c, d, k, color]) => ({ s, r, c, d, k, color }));
  }

  private encode(entries: Entry[]): Uint8Array {
    const bodies = entries.map((e) => this.enc.encode(e.input));
    const buf = new Uint8Array(bodies.reduce((n, b) => n + 12 + b.length, 0));
    const view = new DataView(buf.buffer);
    let o = 0;
    entries.forEach((e, i) => {
      view.setUint32(o, e.r, true);
      view.setUint32(o + 4, e.c, true);
      view.setUint32(o + 8, bodies[i].length, true);
      buf.set(bodies[i], o + 12);
      o += 12 + bodies[i].length;
    });
    return buf;
  }

  /** The cell's contents as typed, formulas normalized. */
  input(sheet: number, r: number, c: number): string {
    this.x.get_input(sheet, r, c);
    return this.out();
  }

  /** A formula as if copied `dr` rows down and `dc` columns right. */
  shift(input: string, dr: number, dc: number): string {
    if (!input.startsWith('=') || (dr === 0 && dc === 0)) return input;
    this.withBytes(this.enc.encode(input), (p, n) => this.x.shift(p, n, dr, dc));
    return this.out();
  }

  /** Export as .xlsx: the opened file with only what changed rewritten, or a new workbook. */
  exportXlsx(): { ok: true; bytes: Uint8Array } | { ok: false; error: string } {
    if (this.x.export_xlsx() === 1) {
      return { ok: true, bytes: new Uint8Array(this.x.memory.buffer, this.x.out_ptr(), this.x.out_len()).slice() };
    }
    return { ok: false, error: this.out() };
  }

  /**
   * The file the workbook came from, for export (importXlsx also sets it).
   * Formulas xlsx-base can't calculate show the file's saved results again,
   * where nothing they read was edited: those changes are returned.
   */
  setSource(bytes: Uint8Array): Change[] {
    this.withBytes(bytes, (p, n) => this.x.set_source(p, n));
    return this.changes();
  }

  /** Why the cell shows what it does, if xlsx-base can't calculate its formula; "" otherwise. */
  note(sheet: number, r: number, c: number): string {
    this.x.get_note(sheet, r, c);
    return this.out();
  }

  /**
   * The viewer's short date code (see locale.ts), once at startup: built-in
   * formats 14 and 22 show through it and typed dates read in its order.
   * Returns false if the engine didn't take it (it keeps Excel's US `m/d/yyyy`).
   */
  setShortDate(code: string): boolean {
    return this.withBytes(this.enc.encode(code), (p, n) => this.x.set_short_date(p, n)) === 1;
  }

  /** What Excel's status bar shows for a selection: count, and the numbers' sum, average, min and max as shown. */
  selectionStats(sheet: number, [r0, c0, r1, c1]: Merge): SelectionStats {
    this.x.selection_stats(sheet, r0, c0, r1, c1);
    return JSON.parse(this.out()) as SelectionStats;
  }

  /** The rows r0..r1 in the order Excel's Sort puts them by column `col`: the source row for each position. */
  sortOrder(sheet: number, r0: number, r1: number, col: number, descending: boolean): number[] {
    this.x.sort_order(sheet, r0, r1, col, descending ? 1 : 0);
    return JSON.parse(this.out()) as number[];
  }

  /** The opened file's default font, [name, points], or null with no file. */
  defaultFont(): [string, number] | null {
    this.x.default_font();
    const t = this.out();
    return t ? (JSON.parse(t) as [string, number]) : null;
  }

  /** Set the clock TODAY and NOW read (a date serial, time as the fraction); returns the cells that changed. */
  setClock(serial: number): Change[] {
    this.x.set_clock(serial);
    return this.changes();
  }

  clearSource() {
    this.x.clear_source();
  }

  /** Open an .xlsx: replaces the workbook with the file's sheets, and remembers the file for export. */
  importXlsx(bytes: Uint8Array): Imported {
    const ok = this.withBytes(bytes, (p, n) => this.x.import_xlsx(p, n));
    if (!ok) return { ok: false, error: this.out() };
    const data = JSON.parse(this.out());
    return { ok: true, sheets: data.sheets, cells: data.cells, formats: data.formats, styles: data.styles, changes: Engine.parseChanges(data.changes) };
  }

  // ---- Pivot tables (changed through applyOps: create_pivot, set_pivot, refresh_pivot, delete_pivot)

  /** Every pivot's model. */
  pivots(): PivotModel[] {
    this.x.pivots();
    return JSON.parse(this.out()) as PivotModel[];
  }

  /** Put back the pivots saved with the sheet (after its cells). */
  restorePivots(list: PivotModel[]): Result<object> {
    const ok = this.withBytes(this.enc.encode(JSON.stringify(list)), (p, n) => this.x.restore_pivots(p, n));
    return ok ? { ok: true } : { ok: false, error: this.out() };
  }

  /** An empty pivot of `area` on `srcSheet`, its table at (row, col) of `sheet`; not yet added. */
  newPivot(sheet: number, row: number, col: number, srcSheet: number, [r0, c0, r1, c1]: Merge): Result<{ pivot: PivotModel }> {
    const ok = this.x.new_pivot(sheet, row, col, srcSheet, r0, c0, r1, c1);
    return ok ? { ok: true, pivot: JSON.parse(this.out()) } : { ok: false, error: this.out() };
  }

  /** Each field's item labels, as the pivot shows them, in item order. */
  pivotLabels(sheet: number, name: string): string[][] {
    const ok = this.withBytes(this.enc.encode(name), (p, n) => this.x.pivot_labels(sheet, p, n));
    return ok ? JSON.parse(this.out()) : [];
  }

  /** Excel's current region around a cell: [r0, c0, r1, c1]. */
  currentRegion(sheet: number, r: number, c: number): Merge {
    this.x.current_region(sheet, r, c);
    return JSON.parse(this.out());
  }

  private withBytes<T>(bytes: Uint8Array, f: (ptr: number, len: number) => T): T {
    const p = this.x.xlsx_base_alloc(bytes.length);
    new Uint8Array(this.x.memory.buffer, p, bytes.length).set(bytes);
    try {
      return f(p, bytes.length);
    } finally {
      this.x.xlsx_base_dealloc(p, bytes.length);
    }
  }

  private out(): string {
    // Memory may have grown during the call, so take a fresh view.
    return this.dec.decode(new Uint8Array(this.x.memory.buffer, this.x.out_ptr(), this.x.out_len()));
  }
}
