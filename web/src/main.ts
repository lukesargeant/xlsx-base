import { spillSpan } from './spill';
import './style.css';
import { Engine, heightForPx, pxForHeight, pxForWidth, widthForPx, type Change, type Entry, type Kind, type Lines, type Merge, type SheetList, type SheetView, type StructEdit, type CondRule } from './engine';
import { cellRect, expand, home, stepOrigin, within } from './merges';
import { forgetSource, loadSource, saveSource } from './source';
import { canInsertRef, findRefs, refText } from './refs';
import { shortDatePattern } from './locale';
import { op, type Op, movedBy } from './ops';
import { fillLine } from './fill';
import { countLines } from './wrapText';
import { FormatCellsDialog } from './formatCells';
import { Sync } from './sync';
import type { Peer } from './protocol';
import { Validation, type Rule } from './validation';
import { barHtml, CondFormats, iconHtml, overlay, type CondStep } from './cf';
import { ChartLayer, currentRegion, guessSeries, opsBetween, type CellKind, type ChartObject } from './charts';
import { Pivots, type PivotStep } from './pivot';
import type { PivotModel } from './pivotModel';
import { embedded, startEmbed, type Embed } from './embed';

// The grid grows to fit what it holds, up to Excel's limits.
const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
let ROWS = 1000;
let COLS = 26;
const HDR = 24; // column header height
const STORE = 'xlsx-base:v1';

type Pos = { r: number; c: number };
type Rect = { r0: number; c0: number; r1: number; c1: number };
/** `s` is the edited cell's sheet, which differs from the one on screen while pointing at another sheet. */
type Edit = { mode: 'enter' | 'edit'; where: 'cell' | 'bar'; s: number };
/** A cell's contents, number format ('' is General) and style JSON ('' is the default look). */
type CellState = { input: string; fmt: string; style: string };
type CellStep = { s: number; r: number; c: number; before: CellState; after: CellState }[];
/** Inserted rows or columns; undone by deleting them (they're empty when inserted). */
type StructStep = { s: number; axis: Axis; at: number; count: number };
/** A row's or column's size (null: the sheet's default) and whether it's hidden. */
type LineVal = { size: number | null; hidden: boolean };
/** Row heights, column widths or hidden lines, before and after. */
type LineStep = { s: number; axis: Axis; items: [number, LineVal, LineVal][] };
/** Merged areas before and after, with the cells merging cleared (Excel keeps only the top-left value). */
type ViewStep = { s: number; merges: [Merge[], Merge[]]; cells: CellStep };
/** A sheet's data validation rules, before and after (validation.ts). */
type RuleStep = { s: number; rules: [Rule[], Rule[]] };
/** A chart added, changed, moved or deleted: it before and after (null where it didn't exist). */
type ChartStep = { chart: { s: number; before: ChartObject | null; after: ChartObject | null } };
type Step = CellStep | StructStep | LineStep | ViewStep | RuleStep | CondStep | ChartStep | PivotStep;
type Axis = 'rows' | 'cols';
/** A change to make: either part may be left as it is. `s` defaults to the active sheet. */
type Target = { s?: number; r: number; c: number; input?: string; fmt?: string; style?: string };

const $ = <T extends HTMLElement = HTMLElement>(id: string) => document.getElementById(id) as T;
const scroller = $('scroller');
const sizer = $('sizer');
const cellsEl = $('cells');
const cursorEl = $('cursor');
const rangeEl = $('range');
const colHdr = $('colhdr');
const rowHdr = $('rowhdr');
const colIn = $('colhdr-in');
const rowIn = $('rowhdr-in');
const nameEl = $('name');
const bar = $<HTMLInputElement>('formula');
const editor = $<HTMLInputElement>('editor');

const engine = await Engine.load('/xlsx_base_engine.wasm');
/**
 * Embedded in a host page (docs/embedding.md): the host owns the file and its
 * storage, so this tab keeps nothing of its own and Open, Save and Share
 * belong to the host.
 */
const isEmbedded = embedded(location.search);
let embed: Embed | null = null;
/** Conditional formats: drawing, presets and the rule list (cf.ts). */
const cf = new CondFormats({
  engine,
  sheet: () => active,
  selection: () => sel(),
  commit: (ops) => commit(ops),
  record: (step) => {
    undos.push(step);
    redos.length = 0;
  },
  changed: () => {
    render();
    save();
  },
  status: (t, e) => status(t, e),
  focus: () => focusGrid(),
});
engine.setShortDate(shortDatePattern());
/** Now as an Excel date serial in the viewer's time zone (days since 30 Dec 1899, time as the fraction). */
const nowSerial = () => (Date.now() - new Date().getTimezoneOffset() * 60_000) / 86_400_000 + 25569;
engine.setClock(nowSerial());
// The short date option (Excel's built-in format 14) shows in the viewer's own order, so label it that way.
const shortDateOption = document.querySelector<HTMLOptionElement>('#fmt option[value="m/d/yyyy"]');
if (shortDateOption) shortDateOption.textContent = new Intl.DateTimeFormat(undefined, { year: 'numeric', month: 'numeric', day: 'numeric' }).format(new Date(2026, 10, 17));

// One number per cell across all sheets, valid as the grid grows:
// sheet * (MAX_ROWS * MAX_COLS) + row * MAX_COLS + col, within 2^53 for any
// realistic number of sheets.
const SHEET_SPAN = MAX_ROWS * MAX_COLS;
const kk = (s: number, r: number, c: number) => s * SHEET_SPAN + r * MAX_COLS + c;
const unkey = (k: number) => ({ s: Math.floor(k / SHEET_SPAN), r: Math.floor((k % SHEET_SPAN) / MAX_COLS), c: k % MAX_COLS });
/** The sheet on screen, and the key of a cell on it. */
let active = 0;
const key = (r: number, c: number) => kk(active, r, c);
const shown = new Map<number, { d: string; k: Kind; color: string }>();
const inputs = new Map<number, string>();
const fmts = new Map<number, string>();
/** Style JSON per cell (see engine/src/style.rs), for cells that aren't the default look. */
const styles = new Map<number, string>();
const stateAt = (s: number, r: number, c: number): CellState => ({
  input: inputs.get(kk(s, r, c)) ?? '',
  fmt: fmts.get(kk(s, r, c)) ?? '',
  style: styles.get(kk(s, r, c)) ?? '',
});
const stateOf = (r: number, c: number) => stateAt(active, r, c);
/** Sheets in tab order, as the engine has them. */
let sheetList: SheetList = [];
/** Where each sheet was scrolled to and what it had selected. */
const views = new Map<number, { cur: Pos; anchor: Pos; top: number; left: number }>();
/**
 * The selection: `cur` is the active cell (where typing goes), `anchor` the
 * opposite corner. As in Excel, extending a selection (Shift+arrows,
 * Shift+click, dragging) moves `anchor` and leaves the active cell where
 * the selection started.
 */
let cur: Pos = { r: 0, c: 0 };
let anchor: Pos = { r: 0, c: 0 };
let edit: Edit | null = null;
const undos: Step[] = [];
const redos: Step[] = [];
/** Pivot tables (pivot.ts), set up once the grid is ready. */
let pivots: Pivots | undefined;

const clamp = (v: number, lo: number, hi: number) => Math.max(lo, Math.min(hi, v));
function colName(c: number): string {
  let s = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
const a1 = (p: Pos) => `${colName(p.c)}${p.r + 1}`;
const inputAt = (p: Pos) => inputs.get(key(p.r, p.c)) ?? '';
const esc = (s: string) => s.replace(/[&<>"]/g, (ch) => `&${({ '&': 'amp', '<': 'lt', '>': 'gt', '"': 'quot' })[ch]};`);

/** The selection, grown to take in whole merged areas, as Excel's does. */
function sel(): Rect {
  const raw = {
    r0: Math.min(anchor.r, cur.r),
    c0: Math.min(anchor.c, cur.c),
    r1: Math.max(anchor.r, cur.r),
    c1: Math.max(anchor.c, cur.c),
  };
  return expand(raw, mergesOf(active));
}

// ---- Merged cells and frozen panes ---------------------------------------

/** Each sheet's merged areas and frozen pane, mirrored from the engine. */
const sheetViews = new Map<number, SheetView>();
const NO_VIEW: SheetView = { merges: [], frozen: [0, 0] };
const mergesOf = (s: number) => (sheetViews.get(s) ?? NO_VIEW).merges;
function readView(s: number) {
  sheetViews.set(s, engine.sheetView(s));
}
/** The cell holding the active cell's value: the top-left of its merge, if it's in one. */
const homeCell = () => home(mergesOf(active), cur);

/** Rows and columns frozen on the active sheet. */
function frozen(): [number, number] {
  const [r, c] = (sheetViews.get(active) ?? NO_VIEW).frozen;
  return [Math.min(r, ROWS - 1), Math.min(c, COLS - 1)];
}
/** Pixels the frozen panes take: [width of the frozen columns, height of the frozen rows]. */
function frozenPx(): [number, number] {
  const [r, c] = frozen();
  return [colX(c), rowY(r)];
}
/** A point in the viewport (pixels from the grid's top-left) as a point on the sheet: frozen panes don't scroll. */
const sheetX = (vx: number) => (vx < frozenPx()[0] ? vx : vx + scroller.scrollLeft);
const sheetY = (vy: number) => (vy < frozenPx()[1] ? vy : vy + scroller.scrollTop);
/** Where a line shows within the scrolled content: frozen ones ride along with the scroll. */
const shownX = (c: number) => colX(c) + (c < frozen()[1] ? scroller.scrollLeft : 0);
const shownY = (r: number) => rowY(r) + (r < frozen()[0] ? scroller.scrollTop : 0);

// ---- Layout ------------------------------------------------------------

/**
 * Row heights and column widths in pixels, by sheet and axis: lines set to a
 * size, the sheet's default, and hidden lines (drawn at zero size).
 */
type AxisPx = { px: Map<number, number>; def: number; hidden: Set<number> };
const linePx = new Map<string, AxisPx>();
const axisPx = (s: number, axis: Axis): AxisPx | undefined => linePx.get(`${s}:${axis}`);

/** Edges of each column and row on the active sheet: xs[c] is column c's left edge, xs[COLS] the right end. */
let xs = new Float64Array(1);
let ys = new Float64Array(1);

function sizePx(axis: Axis, i: number): number {
  const a = axisPx(active, axis);
  if (!a) return axis === 'cols' ? 64 : 20;
  if (a.hidden.has(i)) return 0;
  return a.px.get(i) ?? a.def;
}
const colX = (c: number) => xs[clamp(c, 0, COLS)];
const colW = (c: number) => colX(c + 1) - colX(c);
const rowY = (r: number) => ys[clamp(r, 0, ROWS)];
const rowH = (r: number) => rowY(r + 1) - rowY(r);
const isHidden = (axis: Axis, i: number) => axisPx(active, axis)?.hidden.has(i) ?? false;

/** The index whose span contains `v` pixels in `edges`, preferring a visible line at a shared edge. */
function lineAt(edges: Float64Array, n: number, v: number): number {
  let lo = 0;
  let hi = n - 1;
  while (lo < hi) {
    const mid = (lo + hi + 1) >> 1;
    if (edges[mid] <= v) lo = mid;
    else hi = mid - 1;
  }
  return lo;
}
const colAt = (x: number) => lineAt(xs, COLS, x);
const rowAt = (y: number) => lineAt(ys, ROWS, y);

function layoutCols() {
  xs = new Float64Array(COLS + 1);
  for (let c = 0; c < COLS; c++) xs[c + 1] = xs[c] + sizePx('cols', c);
  sizer.style.width = `${xs[COLS] + 1}px`;
  colIn.style.width = `${xs[COLS]}px`;
}

function layoutRows() {
  ys = new Float64Array(ROWS + 1);
  for (let r = 0; r < ROWS; r++) ys[r + 1] = ys[r] + sizePx('rows', r);
  sizer.style.height = `${ys[ROWS] + 1}px`;
  rowIn.style.height = `${ys[ROWS]}px`;
}

/** Mirror a sheet's row heights, column widths and hidden lines from the engine. */
function readLines(s: number) {
  const l = engine.lines(s);
  for (const axis of ['rows', 'cols'] as Axis[]) {
    const a = l[axis];
    const toPx = axis === 'cols' ? pxForWidth : pxForHeight;
    const px = new Map<number, number>();
    for (const [lo, hi, v] of a.runs) for (let i = lo; i <= hi; i++) px.set(i, toPx(v));
    linePx.set(`${s}:${axis}`, { px, def: toPx(a.default), hidden: new Set(a.hidden) });
  }
  // Merges and the frozen pane move with inserted and deleted lines too.
  readView(s);
}

function resize(rows: number, cols: number) {
  ROWS = clamp(rows, 1, MAX_ROWS);
  COLS = clamp(cols, 1, MAX_COLS);
  layoutCols();
  layoutRows();
  schedule();
}

/** Room for everything in the sheet plus some empty space beyond it. */
function fitToContent() {
  let maxR = 0;
  let maxC = 0;
  for (const k of inputs.keys()) {
    const p = unkey(k);
    if (p.s !== active) continue;
    if (p.r > maxR) maxR = p.r;
    if (p.c > maxC) maxC = p.c;
  }
  resize(Math.max(1000, maxR + 100), Math.max(26, maxC + 6));
}

colIn.style.height = `${HDR}px`;

function place(el: HTMLElement, r: number, c: number, rows: number, cols: number) {
  el.style.left = `${colX(c)}px`;
  el.style.top = `${rowY(r)}px`;
  el.style.width = `${colX(c + cols) - colX(c) + 1}px`;
  el.style.height = `${rowY(r + rows) - rowY(r) + 1}px`;
}

// ---- Charts ------------------------------------------------------------

/** Set by any edit; the next render rereads the active sheet's charts. */
let chartsDirty = true;
const charts = new ChartLayer(
  {
    geo: { colX: (c) => colX(c), rowY: (r) => rowY(r), colAt: (x) => colAt(x), rowAt: (y) => rowAt(y) },
    sheet: () => active,
    charts: (s) => engine.charts(s),
    commit: (ops) => commit(ops) !== null,
    record: (s, before, after) => {
      undos.push({ chart: { s, before, after } });
      redos.length = 0;
      save();
    },
    focusGrid: () => focusGrid(),
  },
  $('charts'),
  $('chartpanel'),
);

/** Insert a column chart of the selection (or the block of data around the active cell), as Excel's Insert Chart does. */
function insertChart() {
  if (edit) commitEdit();
  const s = sel();
  const filled = (r: number, c: number) => inputs.has(key(r, c));
  const single = s.r0 === s.r1 && s.c0 === s.c1;
  const rect = single ? currentRegion(cur.r, cur.c, filled) : { r0: s.r0, c0: s.c0, r1: Math.min(s.r1, ROWS - 1), c1: Math.min(s.c1, COLS - 1) };
  if ((rect.r1 - rect.r0 + 1) * (rect.c1 - rect.c0 + 1) > 50_000) return status('Select fewer cells to chart', true);
  const kindAt = (r: number, c: number): CellKind => {
    const k = shown.get(key(r, c))?.k;
    return k === 'n' ? 'n' : k ? 't' : '';
  };
  const series = guessSeries(rect, kindAt, sheetName(active));
  if (!series.length) return status('Select some numbers to chart', true);
  // Excel's default chart is 5 by 3 inches, placed beside the data.
  const x = colX(rect.c1 + 1) + 16;
  const y = rowY(rect.r0);
  const at = (px: number, py: number): [number, number, number, number] => {
    const c = colAt(px);
    const r = rowAt(py);
    return [c, Math.round((px - colX(c)) * 9525), r, Math.round((py - rowY(r)) * 9525)];
  };
  const id = `c${Date.now().toString(36)}${Math.random().toString(36).slice(2, 7)}`;
  charts.add({
    id,
    name: '',
    anchor: { type: 'two', from: at(x, y), to: at(x + 480, y + 288) },
    kind: 'column',
    grouping: 'clustered',
    markers: false,
    title: null,
    auto_title: true,
    legend: series.length > 1 ? 'b' : null,
    cat_title: null,
    val_title: null,
    series,
  });
}
$('addchart').addEventListener('click', insertChart);

// ---- Rendering ---------------------------------------------------------

let frame = 0;
function schedule() {
  if (!frame) frame = requestAnimationFrame(() => ((frame = 0), render()));
}

/** Format colors ([Red] and so on), tuned for light and dark themes where it matters. */
const cssColor = (name: string) => (['red', 'blue', 'green'].includes(name) ? `var(--fmt-${name})` : name);

/** Text reaching into view from this many columns to the left is still drawn. */
const OVERFLOW_LOOKBACK = 10;

/** A cell's style, parsed from its JSON (see engine/src/style.rs). */
type Look = {
  b?: 1;
  i?: 1;
  u?: 1;
  s?: 1;
  wrap?: 1;
  sz?: number;
  font?: string;
  color?: string;
  fill?: string;
  h?: string;
  v?: string;
  bl?: string;
  br?: string;
  bt?: string;
  bb?: string;
};
const looks = new Map<string, Look>();
function lookOf(json: string | undefined): Look {
  if (!json) return {};
  let l = looks.get(json);
  if (!l) {
    try {
      l = safeLook(JSON.parse(json) as Look);
    } catch {
      l = {};
    }
    looks.set(json, l);
  }
  return l;
}

const HEX = /^#[0-9A-Fa-f]{6}$/;
const WORD = /^[A-Za-z]{1,20}$/;
/**
 * A look's strings go into style attributes, and they come from files and
 * from other people's edits. The engine already keeps them to the schema's
 * values; this is the second lock: colors are hex, alignments and border
 * styles plain words, and a font name has nothing that could end a string.
 */
function safeLook(l: Look): Look {
  const edge = (v?: string) => {
    const [style, color] = (v ?? '').split(' ');
    return WORD.test(style) ? (color && HEX.test(color) ? `${style} ${color}` : style) : undefined;
  };
  return {
    ...l,
    sz: typeof l.sz === 'number' && l.sz > 0 && l.sz < 410 ? l.sz : undefined,
    font: typeof l.font === 'string' ? l.font.replace(/["'\\<>;{}()]/g, '').slice(0, 64) || undefined : undefined,
    color: l.color && HEX.test(l.color) ? l.color : undefined,
    fill: l.fill && HEX.test(l.fill) ? l.fill : undefined,
    h: l.h && WORD.test(l.h) ? l.h : undefined,
    v: l.v && WORD.test(l.v) ? l.v : undefined,
    bl: edge(l.bl),
    br: edge(l.br),
    bt: edge(l.bt),
    bb: edge(l.bb),
  };
}
/** A look as the JSON the engine writes: keys sorted, defaults left out. */
function lookJson(l: Look): string {
  const keys = (Object.keys(l) as (keyof Look)[]).filter((k) => l[k] !== undefined && l[k] !== '' && l[k] !== 0).sort();
  if (!keys.length) return '';
  return JSON.stringify(Object.fromEntries(keys.map((k) => [k, l[k]])));
}

/** Points to pixels, as Excel draws at 100% (a 15pt row is 20px). */
const PX_PER_PT = 4 / 3;
/** The workbook's default font size in points: the file's, or Excel's 11. */
let BASE_PT = 11;
/** Excel's default font stack, after the file's own default font. */
const EXCEL_FONTS = "'Aptos Narrow', Calibri, Carlito, Aptos, 'Arial Narrow', -apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, sans-serif";

/** Draw plain cells in the opened file's default font, as Excel does (or Excel's own, with no file). */
function useDefaultFont() {
  const f = engine.defaultFont();
  BASE_PT = f?.[1] ?? 11;
  const root = document.documentElement.style;
  root.setProperty('--cell-font', f ? `${JSON.stringify(f[0]).replace(/"/g, "'")}, ${EXCEL_FONTS}` : EXCEL_FONTS);
  root.setProperty('--cell-size', `${(BASE_PT * PX_PER_PT).toFixed(2)}px`);
  // Text widths measured with the old font no longer hold.
  cellFamily = '';
  widths.clear();
}

function textCss(l: Look, formatColor: string, h: number): string {
  let css = '';
  if (l.b) css += ';font-weight:700';
  if (l.i) css += ';font-style:italic';
  const deco = [l.u ? 'underline' : '', l.s ? 'line-through' : ''].filter(Boolean).join(' ');
  if (deco) css += `;text-decoration:${deco}`;
  const px = (l.sz ?? BASE_PT) * PX_PER_PT;
  const lh = Math.max(19, Math.round(px * 1.4));
  if (l.sz) css += `;font-size:${px.toFixed(1)}px;line-height:${lh}px`;
  if (l.font) css += `;font-family:${JSON.stringify(l.font).replace(/"/g, "'")},var(--cell-font)`;
  // A number format's color wins, then the cell's; automatic text on a fill is black, as in Excel.
  const color = formatColor ? cssColor(formatColor) : l.color ?? (l.fill ? '#000' : '');
  if (color) css += `;color:${color}`;
  // The fill is drawn on the cell itself; text spilling into neighbours mustn't carry it along.
  if (l.fill) css += ';background:transparent';
  if (l.h) css += `;text-align:${l.h === 'centerContinuous' ? 'center' : l.h === 'fill' || l.h === 'distributed' ? 'left' : l.h}`;
  if (l.wrap) css += `;justify-content:${l.v === 'top' ? 'flex-start' : l.v === 'center' ? 'center' : 'flex-end'}`;
  else {
    // Text sits at the bottom of a tall row unless aligned otherwise, as in Excel.
    const room = Math.max(0, h - lh);
    const pad = l.v === 'top' ? 0 : l.v === 'center' ? Math.floor(room / 2) : room;
    if (pad) css += `;padding-top:${pad}px`;
  }
  return css;
}

const EDGE_CSS: Record<string, string> = {
  thin: '1px solid',
  hair: '1px dotted',
  dotted: '1px dotted',
  dashed: '1px dashed',
  dashDot: '1px dashed',
  dashDotDot: '1px dashed',
  medium: '2px solid',
  mediumDashed: '2px dashed',
  mediumDashDot: '2px dashed',
  mediumDashDotDot: '2px dashed',
  slantDashDot: '2px dashed',
  thick: '3px solid',
  double: '3px double',
};
function borderCss(l: Look): string {
  let css = '';
  for (const [side, v] of [['left', l.bl], ['right', l.br], ['top', l.bt], ['bottom', l.bb]] as const) {
    if (!v) continue;
    const [style, color] = v.split(' ');
    // An automatic border color follows the text color, so it shows in dark mode too.
    css += `border-${side}:${EDGE_CSS[style] ?? '1px solid'} ${color ?? 'var(--fg)'};`;
  }
  return css;
}

/** The canvas font for a cell's look, as `.cell` and `textCss` draw it. */
function fontOf(l: Look): string {
  const family = cellFamily || (cellFamily = getComputedStyle(document.documentElement).getPropertyValue('--cell-font') || 'sans-serif');
  return `${l.i ? 'italic ' : ''}${l.b ? '700 ' : ''}${((l.sz ?? BASE_PT) * PX_PER_PT).toFixed(2)}px ${l.font ? `'${l.font}', ` : ''}${family}`;
}
let cellFamily = '';

/** Pixel widths of drawn texts, by font and text: a redraw measures each once. Cleared when it grows large. */
const widths = new Map<string, number>();
function textWidth(text: string, l: Look): number {
  const font = fontOf(l);
  const k = `${font}\n${text}`;
  let w = widths.get(k);
  if (w === undefined) {
    if (widths.size > 20_000) widths.clear();
    measure.font = font;
    w = measure.measureText(text).width;
    widths.set(k, w);
  }
  return w;
}

/**
 * Gridlines and cells for part of the sheet. A merged area is drawn as one
 * cell showing its top-left value, covering the gridlines inside it; cells it
 * covers aren't drawn, and text stops overflowing at it.
 */
function cellsHtml(r0: number, r1: number, c0: number, c1: number): string {
  if (r1 < r0 || c1 < c0) return '';
  const lc0 = Math.max(0, c0 - OVERFLOW_LOOKBACK);
  const merges = within(mergesOf(active), { r0, c0: lc0, r1, c1 });
  const covered = new Set<number>();
  for (const [mr0, mc0, mr1, mc1] of merges) {
    for (let r = Math.max(r0, mr0); r <= Math.min(r1, mr1); r++) {
      for (let c = Math.max(lc0, mc0); c <= Math.min(c1, mc1); c++) covered.add(key(r, c));
    }
  }
  // Gridlines, under the cells (overflowing text covers them, as in Excel).
  let html = '';
  const [gx, gw, gy, gh] = [colX(c0), colX(c1 + 1) - colX(c0), rowY(r0), rowY(r1 + 1) - rowY(r0)];
  for (let c = c0; c <= c1 + 1; c++) html += `<div class="vl" style="left:${colX(c)}px;top:${gy}px;height:${gh}px"></div>`;
  for (let r = r0; r <= r1 + 1; r++) html += `<div class="hl" style="top:${rowY(r)}px;left:${gx}px;width:${gw}px"></div>`;
  // Fills under the text; borders over everything, on the gridlines, as Excel draws them.
  let fills = '';
  let text = '';
  let borders = '';
  const cond = cf.looks(active, r0, r1, lc0, c1, key);
  for (let r = r0; r <= r1; r++) {
    const h = rowH(r) - 1;
    if (h <= 0) continue; // a hidden row
    for (let c = lc0; c <= c1; c++) {
      const k = key(r, c);
      if (covered.has(k)) continue;
      const v = shown.get(k);
      const json = styles.get(k);
      // Conditional formats lay their format over the cell's style, and may draw a bar or icon.
      const cl = cond.get(k);
      if (!json && !cl && (!v || v.d === '')) continue;
      const look = cl ? overlay(lookOf(json), cl.fmt) : lookOf(json);
      const cw = colW(c);
      if (c >= c0 && cw > 0) {
        if (look.fill) fills += `<div class="fill" style="left:${colX(c)}px;top:${rowY(r)}px;width:${cw + 1}px;height:${h + 2}px;background:${look.fill}"></div>`;
        if (cl) fills += barHtml(cl, colX(c), rowY(r), cw, h) + iconHtml(cl, colX(c), rowY(r), h);
        const edges = borderCss(look);
        if (edges) borders += `<div class="bd" style="left:${colX(c)}px;top:${rowY(r)}px;width:${cw + 1}px;height:${h + 2}px;${edges}"></div>`;
      }
      const d = cl?.hide ? '' : (cl?.d ?? v?.d ?? '');
      if (!v || d === '') continue;
      let span = 1;
      // Text runs on over empty neighbours to the right, unless it's wrapped or
      // aligned otherwise, but only as far as it reaches (spill.ts).
      const spills = v.k === 't' && !look.wrap && (!look.h || look.h === 'left');
      if (spills) {
        let free = 1;
        while (c + free <= c1 && !inputs.has(key(r, c + free)) && !covered.has(key(r, c + free))) free++;
        if (free > 1) span = spillSpan(textWidth(d, look), (i) => colW(c + i), free);
      } else if (c < c0) continue;
      if (c + span <= c0) continue;
      const w = colX(c + span) - colX(c) - 1;
      if (w <= 0) continue; // a hidden (zero-width) column
      text += `<div class="cell ${v.k}${look.wrap ? ' wrap' : ''}${cl?.icon ? ' cfi' : ''}${cl?.bar || cl?.icon ? ' cfx' : ''}" style="left:${colX(c) + 1}px;top:${rowY(r) + 1}px;width:${w}px;height:${h}px${textCss(look, v.color, h)}">${
        look.wrap ? `<span>${esc(d)}</span>` : esc(d)
      }</div>`;
    }
  }
  // A merged area takes its top-left cell's value and style across the whole area.
  for (const [mr0, mc0, mr1, mc1] of merges) {
    const w = colX(mc1 + 1) - colX(mc0) - 1;
    const h = rowY(mr1 + 1) - rowY(mr0) - 1;
    if (w <= 0 || h <= 0) continue;
    const v = shown.get(key(mr0, mc0));
    const look = lookOf(styles.get(key(mr0, mc0)));
    const [x, y] = [colX(mc0), rowY(mr0)];
    if (look.fill) fills += `<div class="fill" style="left:${x}px;top:${y}px;width:${w + 2}px;height:${h + 2}px;background:${look.fill}"></div>`;
    const edges = borderCss(look);
    if (edges) borders += `<div class="bd" style="left:${x}px;top:${y}px;width:${w + 2}px;height:${h + 2}px;${edges}"></div>`;
    text += `<div class="cell merged ${v?.k ?? ''}${look.wrap ? ' wrap' : ''}" style="left:${x + 1}px;top:${y + 1}px;width:${w}px;height:${h}px${textCss(look, v?.color ?? '', h)}">${
      v ? (look.wrap ? `<span>${esc(v.d)}</span>` : esc(v.d)) : ''
    }</div>`;
  }
  return html + fills + text + borders;
}

/**
 * Frozen panes are layers stuck to the grid's top and left edges (CSS
 * sticky, so they keep up with scrolling without waiting for script), drawn
 * over the scrolling cells in the same coordinates. Each holds its cells and
 * a copy of the selection and reference outlines, clipped to the pane.
 */
const pins = (['top', 'left', 'corner'] as const).map((name) => {
  const wrap = $(`pin-${name}`);
  return { name, wrap, pane: wrap.firstElementChild as HTMLElement, cells: wrap.querySelector<HTMLElement>('.pcells')!, decor: wrap.querySelector<HTMLElement>('.pdecor')! };
});
const colPin = $('colhdr-pin');
const rowPin = $('rowhdr-pin');

function drawPins(r0: number, r1: number, c0: number, c1: number) {
  const [fr, fc] = frozen();
  const [fx, fy] = frozenPx();
  for (const p of pins) {
    const on = p.name === 'top' ? fr > 0 : p.name === 'left' ? fc > 0 : fr > 0 && fc > 0;
    p.wrap.hidden = !on;
    if (!on) continue;
    const [w, h] = p.name === 'top' ? [colX(COLS), fy] : p.name === 'left' ? [fx, rowY(ROWS)] : [fx, fy];
    p.pane.style.width = `${w}px`;
    p.pane.style.height = `${h}px`;
    p.cells.innerHTML =
      p.name === 'top' ? cellsHtml(0, fr - 1, c0, c1) : p.name === 'left' ? cellsHtml(r0, r1, 0, fc - 1) : cellsHtml(0, fr - 1, 0, fc - 1);
  }
  drawPinDecor();
}

/** Outlines drawn by drawRefs (references and the pointing border), copied into frozen panes. */
let refsHtml = '';

function box(cls: string, r: Rect): string {
  return `<div class="${cls}" style="left:${colX(r.c0)}px;top:${rowY(r.r0)}px;width:${colX(r.c1 + 1) - colX(r.c0) + 1}px;height:${rowY(r.r1 + 1) - rowY(r.r0) + 1}px"></div>`;
}

function drawPinDecor() {
  const [fr, fc] = frozen();
  if (!fr && !fc) return;
  const s = sel();
  const one = cellRect(mergesOf(active), cur);
  const single = s.r0 === one.r0 && s.c0 === one.c0 && s.r1 === one.r1 && s.c1 === one.c1;
  const html = refsHtml + (single ? '' : box('pin-range', s)) + box('pin-cursor', one);
  for (const p of pins) if (!p.wrap.hidden) p.decor.innerHTML = html;
}

function render() {
  if (chartsDirty) {
    chartsDirty = false;
    charts.refresh();
  }
  const top = scroller.scrollTop;
  const left = scroller.scrollLeft;
  const [fr, fc] = frozen();
  const [fx, fy] = frozenPx();
  // What scrolls into view below and right of the frozen panes.
  const r0 = Math.max(fr, rowAt(top + fy) - 4);
  const r1 = Math.min(ROWS - 1, rowAt(top + scroller.clientHeight) + 4);
  const c0 = Math.max(fc, colAt(left + fx) - 1);
  const c1 = Math.min(COLS - 1, colAt(left + scroller.clientWidth) + 1);
  const s = sel();
  cellsEl.innerHTML = cellsHtml(r0, r1, c0, c1);
  drawPins(r0, r1, c0, c1);
  validation.drawCircles(r0, r1, c0, c1);
  pivots?.decorate();

  const rowHead = (r: number) => {
    const h = rowH(r);
    if (!h) return '';
    // A heavier edge marks where hidden rows are, as in Excel.
    const gap = r > 0 && isHidden('rows', r - 1) ? ' gap' : '';
    return `<div class="rh${r >= s.r0 && r <= s.r1 ? ' on' : ''}${gap}" style="top:${rowY(r)}px;height:${h}px;line-height:${h - 1}px">${r + 1}</div>`;
  };
  const colHead = (c: number) => {
    if (!colW(c)) return '';
    const gap = c > 0 && isHidden('cols', c - 1) ? ' gap' : '';
    return `<div class="ch${c >= s.c0 && c <= s.c1 ? ' on' : ''}${gap}" style="left:${colX(c)}px;width:${colW(c)}px">${colName(c)}</div>`;
  };
  let rows = '';
  for (let r = r0; r <= r1; r++) rows += rowHead(r);
  rowIn.innerHTML = rows;
  let cols = '';
  for (let c = c0; c <= c1; c++) cols += colHead(c);
  colIn.innerHTML = cols;
  // Headers of frozen lines stay put, over the scrolling ones.
  let pinned = '';
  for (let r = 0; r < fr; r++) pinned += rowHead(r);
  rowPin.innerHTML = pinned;
  rowPin.hidden = !fr;
  rowPin.style.height = `${fy}px`;
  pinned = '';
  for (let c = 0; c < fc; c++) pinned += colHead(c);
  colPin.innerHTML = pinned;
  colPin.hidden = !fc;
  colPin.style.width = `${fx}px`;
  drawFilterButtons();
}

function drawSelection() {
  const s = sel();
  // A merged area is one cell: selecting just it is a single selection, named by its top-left cell.
  const one = cellRect(mergesOf(active), cur);
  const single = s.r0 === one.r0 && s.c0 === one.c0 && s.r1 === one.r1 && s.c1 === one.c1;
  rangeEl.hidden = single;
  if (!single) place(rangeEl, s.r0, s.c0, s.r1 - s.r0 + 1, s.c1 - s.c0 + 1);
  place(cursorEl, one.r0, one.c0, one.r1 - one.r0 + 1, one.c1 - one.c0 + 1);
  if (!edit) placeEditor();
  nameEl.textContent = single ? a1({ r: one.r0, c: one.c0 }) : `${a1({ r: s.r0, c: s.c0 })}:${a1({ r: s.r1, c: s.c1 })}`;
  drawPinDecor();
  validation.sync();
  drawPeers();
  sync?.select({ sheet: active, row: cur.r, col: cur.c });
  drawStats();
  // The fill handle sits on the selection's bottom-right corner.
  fillHandle.style.left = `${colX(s.c1 + 1) - 3}px`;
  fillHandle.style.top = `${rowY(s.r1 + 1) - 3}px`;
}

// ---- AutoFill: dragging the fill handle ------------------------------------

const fillHandle = $('fillhandle');
const fillTarget = $('filltarget');
let fillDrag: { s: Rect; to: Rect | null } | null = null;

/** What dragging the handle to `p` would fill: the selection grown down, up, right or left, whichever reaches further. */
function fillArea(s: Rect, p: Pos): Rect | null {
  const down = p.r - s.r1;
  const up = s.r0 - p.r;
  const right = p.c - s.c1;
  const left = s.c0 - p.c;
  const v = Math.max(down, up);
  const h = Math.max(right, left);
  if (v <= 0 && h <= 0) return null;
  if (v >= h) return down > 0 ? { ...s, r0: s.r1 + 1, r1: p.r } : { ...s, r0: p.r, r1: s.r0 - 1 };
  return right > 0 ? { ...s, c0: s.c1 + 1, c1: p.c } : { ...s, c0: p.c, c1: s.c0 - 1 };
}

fillHandle.addEventListener('pointerdown', (e) => {
  if (e.button !== 0) return;
  e.preventDefault();
  e.stopPropagation();
  if (edit) commitEdit();
  fillDrag = { s: sel(), to: null };
  fillHandle.setPointerCapture(e.pointerId);
});
fillHandle.addEventListener('pointermove', (e) => {
  if (!fillDrag) return;
  const to = fillArea(fillDrag.s, cellAt(e));
  fillDrag.to = to;
  fillTarget.hidden = !to;
  if (to) {
    const r0 = Math.min(to.r0, fillDrag.s.r0), c0 = Math.min(to.c0, fillDrag.s.c0);
    const r1 = Math.max(to.r1, fillDrag.s.r1), c1 = Math.max(to.c1, fillDrag.s.c1);
    place(fillTarget, r0, c0, r1 - r0 + 1, c1 - c0 + 1);
  }
});
fillHandle.addEventListener('pointerup', () => {
  const d = fillDrag;
  fillDrag = null;
  fillTarget.hidden = true;
  if (!d?.to) return;
  autoFill(d.s, d.to);
});
fillHandle.addEventListener('pointercancel', () => {
  fillDrag = null;
  fillTarget.hidden = true;
});
// A double-click fills down as far as the data in the column beside it, as in Excel.
fillHandle.addEventListener('dblclick', () => {
  const s = sel();
  const filled = (r: number, c: number) => inputs.has(key(r, c));
  const side = s.c0 > 0 && filled(s.r1 + 1, s.c0 - 1) ? s.c0 - 1 : filled(s.r1 + 1, s.c1 + 1) ? s.c1 + 1 : -1;
  if (side < 0) return;
  let last = s.r1 + 1;
  while (last + 1 < ROWS && filled(last + 1, side)) last++;
  autoFill(s, { ...s, r0: s.r1 + 1, r1: last });
});

/** Fill `to` (beside the selection `s`) by continuing `s`, one row or column at a time (fill.ts). */
function autoFill(s: Rect, to: Rect) {
  const vertical = to.c0 === s.c0 && to.c1 === s.c1;
  const backward = vertical ? to.r1 < s.r0 : to.c1 < s.c0;
  const count = vertical ? to.r1 - to.r0 + 1 : to.c1 - to.c0 + 1;
  const entries: Target[] = [];
  if (vertical) {
    for (let c = s.c0; c <= s.c1; c++) {
      const src = Array.from({ length: s.r1 - s.r0 + 1 }, (_, i) => stateOf(s.r0 + i, c));
      fillLine(src, count, backward, (input, k) => engine.shift(input, k, 0)).forEach((cell, j) =>
        entries.push({ r: backward ? s.r0 - 1 - j : s.r1 + 1 + j, c, ...cell }),
      );
    }
  } else {
    for (let r = s.r0; r <= s.r1; r++) {
      const src = Array.from({ length: s.c1 - s.c0 + 1 }, (_, i) => stateOf(r, s.c0 + i));
      fillLine(src, count, backward, (input, k) => engine.shift(input, 0, k)).forEach((cell, j) =>
        entries.push({ r, c: backward ? s.c0 - 1 - j : s.c1 + 1 + j, ...cell }),
      );
    }
  }
  change(entries);
  // The filled cells join the selection, its corner on the source side active.
  if (backward) {
    cur = { r: s.r1, c: s.c1 };
    anchor = vertical ? { r: to.r0, c: s.c0 } : { r: s.r0, c: to.c0 };
  } else {
    cur = { r: s.r0, c: s.c0 };
    anchor = vertical ? { r: to.r1, c: s.c1 } : { r: s.r1, c: to.c1 };
  }
  afterMove(false);
  focusGrid();
}

// ---- Excel's window: ribbon tabs, formula bar buttons, status bar ---------

/** The formula bar's ✕ and ✓, live while a cell is being edited, as in Excel. */
function syncFxButtons() {
  fxCancel.disabled = fxEnter.disabled = !edit;
}
const fxCancel = $<HTMLButtonElement>('fx-cancel');
const fxEnter = $<HTMLButtonElement>('fx-enter');
// Pressing them mustn't take focus from the editor first (that would commit).
for (const b of [fxCancel, fxEnter]) b.addEventListener('pointerdown', (e) => e.preventDefault());
fxCancel.addEventListener('click', () => edit && endEdit());
fxEnter.addEventListener('click', () => edit && commitEdit());

/** Average, Count and Sum of the selection, at the right of the status bar, as Excel shows them. */
const statsEl = $('stats');
function drawStats() {
  const s = sel();
  if (s.r0 === s.r1 && s.c0 === s.c1) return void (statsEl.textContent = '');
  const st = engine.selectionStats(active, [s.r0, s.c0, s.r1, s.c1]);
  const parts: string[] = [];
  if (st.count > 1 || st.numbers) {
    if (st.average !== undefined) parts.push(`Average: ${st.average}`);
    parts.push(`Count: ${st.count}`);
    if (st.sum !== undefined) parts.push(`Sum: ${st.sum}`);
  }
  statsEl.textContent = parts.join('\u2003');
}

/** The ribbon's tabs: each shows its own group of commands. */
const ribbonTabs = [...document.querySelectorAll<HTMLButtonElement>('#rtabs [data-tab]')];
for (const t of ribbonTabs) {
  t.addEventListener('click', () => {
    for (const o of ribbonTabs) o.setAttribute('aria-selected', String(o === t));
    for (const g of document.querySelectorAll<HTMLElement>('#tools .rgroup')) g.hidden = g.dataset.tab !== t.dataset.tab;
    focusGrid();
  });
}
/**
 * AutoSum, as Excel's Σ: with one cell selected, start a SUM of the numbers
 * running up from it (or else left of it) and leave it to be confirmed;
 * with a range selected, total each of its columns in the row below.
 */
function autoSum() {
  if (edit) commitEdit();
  const isNum = (r: number, c: number) => shown.get(key(r, c))?.k === 'n';
  const s = sel();
  if (s.r0 === s.r1 && s.c0 === s.c1) {
    const { r, c } = cur;
    let range = '';
    if (r > 0 && isNum(r - 1, c)) {
      let top = r - 1;
      while (top > 0 && isNum(top - 1, c)) top--;
      range = `${a1({ r: top, c })}:${a1({ r: r - 1, c })}`;
    } else if (c > 0 && isNum(r, c - 1)) {
      let left = c - 1;
      while (left > 0 && isNum(r, left - 1)) left--;
      range = `${a1({ r, c: left })}:${a1({ r, c: c - 1 })}`;
    }
    startEdit('edit', `=SUM(${range})`);
    // With nothing to total, the caret waits inside the brackets for a range.
    if (!range) editor.setSelectionRange(5, 5);
    return;
  }
  const r = Math.min(s.r1 + 1, ROWS - 1);
  const totals: Target[] = [];
  for (let c = s.c0; c <= s.c1; c++) {
    let any = false;
    for (let i = s.r0; i <= s.r1 && !any; i++) any = isNum(i, c);
    if (any) totals.push({ r, c, input: `=SUM(${a1({ r: s.r0, c })}:${a1({ r: s.r1, c })})` });
  }
  if (!totals.length) return status('Nothing to total: select numbers, or the cell below them', true);
  change(totals);
  afterMove(false);
  focusGrid();
}
$('autosum').addEventListener('click', autoSum);

/**
 * Sort, as Excel's Sort A→Z and Z→A: the data around a single selected cell
 * (or the selection), by the active cell's column. A first row of text over
 * other kinds of values (or in bold) is taken as headings and stays put, as
 * Excel guesses. Formulas move with their rows, as if cut and pasted there.
 */
function sortData(descending: boolean, fixed?: { rect: Rect; col: number }) {
  if (edit) commitEdit();
  const s = sel();
  const filled = (r: number, c: number) => inputs.has(key(r, c));
  const single = s.r0 === s.r1 && s.c0 === s.c1;
  const rect = fixed ? { ...fixed.rect } : single ? currentRegion(cur.r, cur.c, filled) : { r0: s.r0, c0: s.c0, r1: Math.min(s.r1, ROWS - 1), c1: Math.min(s.c1, COLS - 1) };
  if (rect.r1 <= rect.r0) return status('Select the data to sort, or a cell in it', true);
  if (within(mergesOf(active), rect).length) return status('To sort, all the merged cells need to be the same size: unmerge them first', true);
  const kind = (r: number, c: number) => shown.get(key(r, c))?.k ?? '';
  let headings = true;
  let differs = false;
  for (let c = rect.c0; c <= rect.c1; c++) {
    const top = kind(rect.r0, c);
    if (top && top !== 't') headings = false;
    if (top === 't' && kind(rect.r0 + 1, c) && kind(rect.r0 + 1, c) !== 't') differs = true;
  }
  const bold = lookOf(styles.get(key(rect.r0, rect.c0))).b;
  // A filter's range always has its headings in the first row.
  if (fixed || (headings && (differs || bold))) rect.r0++;
  if (rect.r1 <= rect.r0) return;
  const col = fixed ? fixed.col : clamp(cur.c, rect.c0, rect.c1);
  const order = engine.sortOrder(active, rect.r0, rect.r1, col, descending);
  const entries: Target[] = [];
  order.forEach((from, i) => {
    const to = rect.r0 + i;
    if (from === to) return;
    for (let c = rect.c0; c <= rect.c1; c++) {
      const st = stateOf(from, c);
      entries.push({ r: to, c, input: st.input.startsWith('=') ? engine.shift(st.input, to - from, 0) : st.input, fmt: st.fmt, style: st.style });
    }
  });
  if (entries.length) change(entries);
  // The selection stays as it was, as in Excel.
  afterMove(false);
  focusGrid();
}
$('sort-asc').addEventListener('click', () => sortData(false));

// ---- Filter (Data ▸ Filter, ⌘⇧L): dropdowns on the headings that hide rows --------

type FilterColumn = { col: number; values?: string[]; blanks?: boolean; xml?: string };
type AutoFilter = { area: Merge; columns: FilterColumn[]; rows: number[] };

function sheetFilter(): AutoFilter | null {
  const t = engine.call('auto_filter', [active]).out;
  return t ? (JSON.parse(t) as AutoFilter) : null;
}

/** Turn the filter on (over the data around the selection, headings in its first row) or off. */
function toggleFilter() {
  if (edit) commitEdit();
  if (sheetFilter()) {
    commit([op({ op: 'set_filter', sheet: active, filter: null })]);
  } else {
    const s = sel();
    const filled = (r: number, c: number) => inputs.has(key(r, c));
    const single = s.r0 === s.r1 && s.c0 === s.c1;
    const rect = single ? currentRegion(cur.r, cur.c, filled) : { r0: s.r0, c0: s.c0, r1: Math.min(s.r1, ROWS - 1), c1: Math.min(s.c1, COLS - 1) };
    if (!filled(rect.r0, rect.c0) && rect.r0 === rect.r1 && rect.c0 === rect.c1) return status('Select a cell in your data to filter it', true);
    commit([op({ op: 'set_filter', sheet: active, filter: { area: [rect.r0, rect.c0, rect.r1, rect.c1], columns: [], rows: [] } })]);
  }
  save();
  render();
  focusGrid();
}
$('filter-btn').addEventListener('click', toggleFilter);

/** Apply a filter with these columns: the engine says which rows go, and the change is one operation. */
function applyFilter(f: AutoFilter, columns: FilterColumn[]) {
  const next = { area: f.area, columns, rows: [] as number[] };
  const res = engine.call('filter_rows', [active], JSON.stringify(next));
  if (!res.ret) return status(res.out, true);
  next.rows = JSON.parse(res.out) as number[];
  commit([op({ op: 'set_filter', sheet: active, filter: next })]);
  save();
  const total = f.area[2] - f.area[0];
  // Excel's status bar says how many rows the filter leaves.
  if (columns.length) status(`${total - next.rows.length} of ${total} records found`);
  render();
}

const filterLayer = document.createElement('div');
filterLayer.id = 'filterbtns';
sizer.append(filterLayer);
/** The dropdown buttons on the filter's headings; a filtered column's shows a funnel. */
function drawFilterButtons() {
  const f = sheetFilter();
  $('filter-btn').setAttribute('aria-pressed', String(!!f));
  if (!f) return void (filterLayer.innerHTML = '');
  const [r0, c0, , c1] = f.area;
  let html = '';
  for (let c = c0; c <= c1; c++) {
    if (!colW(c)) continue;
    const on = f.columns.some((k) => k.col === c - c0);
    const h = rowY(r0 + 1) - rowY(r0);
    html += `<button type="button" class="fbtn${on ? ' on' : ''}" data-col="${c}" title="${on ? 'Filtered: change or clear' : 'Sort and filter'}" style="left:${colX(c + 1) - 18}px;top:${rowY(r0) + (h - 17) / 2}px">${on ? '⧩' : '▾'}</button>`;
  }
  filterLayer.innerHTML = html;
}

const filterPop = document.createElement('div');
filterPop.id = 'filterpop';
filterPop.setAttribute('role', 'dialog');
filterPop.hidden = true;
document.body.append(filterPop);

filterLayer.addEventListener('pointerdown', (e) => {
  const b = (e.target as HTMLElement).closest<HTMLButtonElement>('.fbtn');
  if (!b) return;
  e.preventDefault();
  e.stopPropagation();
  openFilterPop(Number(b.dataset.col), b.getBoundingClientRect());
});

/** Excel's filter dropdown: sort, search, a checklist of the column's values, OK and Cancel. */
function openFilterPop(col: number, at: DOMRect) {
  const f = sheetFilter();
  if (!f) return;
  const [r0, c0, r1, c1] = f.area;
  const t = engine.call('filter_values', [active, col]).out;
  const { values, blanks } = JSON.parse(t) as { values: string[]; blanks: boolean };
  const current = f.columns.find((k) => k.col === col - c0);
  const kept = (v: string) => !current || (current.values ? current.values.some((x) => x.toLowerCase() === v.toLowerCase()) : true);
  const esc = (v: string) => v.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
  const items = values.map((v, i) => `<label><input type="checkbox" data-i="${i}"${kept(v) ? ' checked' : ''}> ${esc(v)}</label>`).join('');
  const blankItem = blanks ? `<label><input type="checkbox" data-blank${!current || current.blanks ? ' checked' : ''}> (Blanks)</label>` : '';
  filterPop.innerHTML =
    '<button type="button" data-act="asc">Sort A → Z</button><button type="button" data-act="desc">Sort Z → A</button><hr>' +
    (current ? `<button type="button" data-act="clear">Clear filter from "${esc(inputs.get(key(r0, col)) ?? colName(col))}"</button><hr>` : '') +
    (current?.xml ? '<p class="fnote">This column has a filter xlsx-base can\'t edit (from the file). Choosing values replaces it.</p>' : '') +
    '<input type="search" placeholder="Search" aria-label="Search the values" spellcheck="false">' +
    `<div class="flist"><label><input type="checkbox" data-all> (Select all)</label>${items}${blankItem}</div>` +
    '<div class="fbar"><button type="button" data-act="ok" class="primary">OK</button><button type="button" data-act="cancel">Cancel</button></div>';
  filterPop.hidden = false;
  const box = filterPop.getBoundingClientRect();
  filterPop.style.left = `${clamp(at.right - box.width, 8, innerWidth - box.width - 8)}px`;
  filterPop.style.top = `${clamp(at.bottom + 2, 8, innerHeight - box.height - 8)}px`;
  const boxes = () => [...filterPop.querySelectorAll<HTMLInputElement>('.flist input:not([data-all])')];
  const all = filterPop.querySelector<HTMLInputElement>('[data-all]')!;
  const syncAll = () => {
    const shown = boxes().filter((b) => !b.closest('label')!.hidden);
    all.checked = shown.every((b) => b.checked);
    all.indeterminate = !all.checked && shown.some((b) => b.checked);
  };
  syncAll();
  all.addEventListener('change', () => {
    for (const b of boxes()) if (!b.closest('label')!.hidden) b.checked = all.checked;
  });
  for (const b of boxes()) b.addEventListener('change', syncAll);
  const search = filterPop.querySelector<HTMLInputElement>('input[type=search]')!;
  search.addEventListener('input', () => {
    const q = search.value.toLowerCase();
    for (const b of boxes()) {
      const label = b.closest('label')!;
      label.hidden = !!q && !label.textContent!.toLowerCase().includes(q);
      // Searching keeps only what matches, as in Excel.
      if (q) b.checked = !label.hidden;
    }
    syncAll();
  });
  search.focus();
  filterPop.onclick = (e) => {
    const act = (e.target as HTMLElement).closest<HTMLButtonElement>('button')?.dataset.act;
    if (!act) return;
    closeFilterPop();
    const others = f.columns.filter((k) => k.col !== col - c0);
    if (act === 'asc' || act === 'desc') sortData(act === 'desc', { rect: { r0, c0, r1, c1 }, col });
    else if (act === 'clear') applyFilter(f, others);
    else if (act === 'ok') {
      const picked = boxes().filter((b) => b.dataset.i !== undefined && b.checked).map((b) => values[Number(b.dataset.i)]);
      const keepBlanks = !!filterPop.querySelector<HTMLInputElement>('[data-blank]')?.checked;
      const everything = picked.length === values.length && (keepBlanks || !blanks);
      if (!picked.length && !keepBlanks) return status('Choose at least one value to show', true);
      applyFilter(f, everything ? others : [...others, { col: col - c0, values: picked, blanks: keepBlanks }]);
    }
    focusGrid();
  };
  filterPop.onkeydown = (e) => {
    e.stopPropagation();
    if (e.key === 'Escape') {
      closeFilterPop();
      focusGrid();
    } else if (e.key === 'Enter' && e.target instanceof HTMLInputElement) {
      filterPop.querySelector<HTMLButtonElement>('[data-act="ok"]')!.click();
    }
  };
}
function closeFilterPop() {
  filterPop.hidden = true;
  filterPop.onclick = null;
}
document.addEventListener('pointerdown', (e) => {
  if (!filterPop.hidden && !filterPop.contains(e.target as Node)) closeFilterPop();
});

// ---- Find and Replace (⌘F) ---------------------------------------------------

const findEl = document.createElement('div');
findEl.id = 'find';
findEl.setAttribute('role', 'dialog');
findEl.setAttribute('aria-label', 'Find and replace');
findEl.hidden = true;
findEl.innerHTML =
  '<input name="what" placeholder="Find" aria-label="Find" spellcheck="false" autocomplete="off" />' +
  '<input name="with" placeholder="Replace with" aria-label="Replace with" spellcheck="false" autocomplete="off" />' +
  '<button type="button" data-act="next" title="Find next (Enter; ⇧Enter for previous)">Find next</button>' +
  '<button type="button" data-act="one">Replace</button>' +
  '<button type="button" data-act="all">Replace all</button>' +
  '<button type="button" data-act="close" aria-label="Close" title="Close (Esc)">✕</button>';
document.body.append(findEl);
const findWhat = findEl.querySelector<HTMLInputElement>('[name="what"]')!;
const findWith = findEl.querySelector<HTMLInputElement>('[name="with"]')!;

function openFind() {
  if (edit) commitEdit();
  findEl.hidden = false;
  findWhat.focus();
  findWhat.select();
}

/** The active sheet's cells whose contents (formulas as typed, as Excel's "Look in: Formulas") contain `what`, by rows. */
function findCells(what: string): Pos[] {
  const needle = what.toLowerCase();
  const out: Pos[] = [];
  for (const [k, input] of inputs) {
    const p = unkey(k);
    if (p.s === active && input.toLowerCase().includes(needle)) out.push({ r: p.r, c: p.c });
  }
  return out.sort((a, b) => a.r - b.r || a.c - b.c);
}

/** Select the next (or previous) match after the active cell, wrapping round. */
function findNext(back = false): boolean {
  const what = findWhat.value;
  if (!what) return false;
  const hits = findCells(what);
  if (!hits.length) {
    status(`xlsx-base couldn't find "${what}" on this sheet`, true);
    return false;
  }
  const after = (p: Pos) => p.r > cur.r || (p.r === cur.r && p.c > cur.c);
  const before = (p: Pos) => p.r < cur.r || (p.r === cur.r && p.c < cur.c);
  const hit = back ? [...hits].reverse().find(before) ?? hits[hits.length - 1] : hits.find(after) ?? hits[0];
  cur = anchor = hit;
  afterMove();
  return true;
}

/** `input` with every `what` (any case) replaced. */
const replaced = (input: string, what: string, by: string) => input.replace(new RegExp(what.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'), () => by);

function replaceOne() {
  const what = findWhat.value;
  const input = inputs.get(key(cur.r, cur.c));
  if (what && input?.toLowerCase().includes(what.toLowerCase())) change([{ r: cur.r, c: cur.c, input: replaced(input, what, findWith.value) }], { infer: true });
  findNext();
}

function replaceAll() {
  const what = findWhat.value;
  if (!what) return;
  const hits = findCells(what);
  if (!hits.length) return status(`xlsx-base couldn't find "${what}" on this sheet`, true);
  change(hits.map((p) => ({ r: p.r, c: p.c, input: replaced(inputs.get(key(p.r, p.c))!, what, findWith.value) })), { infer: true });
  status(`Made ${hits.length} replacement${hits.length === 1 ? '' : 's'}`);
  render();
}

findEl.addEventListener('click', (e) => {
  const act = (e.target as HTMLElement).closest<HTMLButtonElement>('button')?.dataset.act;
  if (act === 'next') findNext();
  else if (act === 'one') replaceOne();
  else if (act === 'all') replaceAll();
  else if (act === 'close') closeFind();
});
findEl.addEventListener('keydown', (e) => {
  e.stopPropagation();
  if (e.key === 'Escape') closeFind();
  else if (e.key === 'Enter') {
    e.preventDefault();
    if (e.target === findWith && (e.metaKey || e.ctrlKey)) replaceAll();
    else findNext(e.shiftKey);
  }
});
function closeFind() {
  findEl.hidden = true;
  focusGrid();
}
$('sort-desc').addEventListener('click', () => sortData(true));

$('undo').addEventListener('click', () => {
  if (edit) endEdit();
  else history(undos, redos, true);
  focusGrid();
});
$('redo').addEventListener('click', () => {
  if (edit) commitEdit();
  history(redos, undos, false);
  focusGrid();
});
$('freeze-top').addEventListener('click', () => (freeze(1, 0), focusGrid()));
$('freeze-first').addEventListener('click', () => (freeze(0, 1), focusGrid()));
$('freeze-here').addEventListener('click', () => {
  const at = homeCell();
  if (at.r || at.c) freeze(at.r, at.c);
  else status('Select the cell below and right of what should stay visible', true);
  focusGrid();
});
$('unfreeze').addEventListener('click', () => (freeze(0, 0), focusGrid()));

/**
 * Keyboard focus. With a mouse or keyboard, an invisible input sits on the
 * active cell, so text from any source (keys, IME, dictation, autofill) starts
 * an edit. After a touch tap, the grid itself takes focus instead, so the
 * on-screen keyboard only appears when you choose to edit.
 */
let lastPointer = 'mouse';
function focusGrid() {
  if (lastPointer === 'touch') scroller.focus({ preventScroll: true });
  else editor.focus({ preventScroll: true });
}

const gridFocused = () => document.activeElement === scroller || document.activeElement === editor;

/** The active cell's box as it shows (its whole merged area; frozen cells where they're pinned). */
function curBox() {
  const m = cellRect(mergesOf(active), cur);
  return { x: shownX(m.c0), y: shownY(m.r0), w: colX(m.c1 + 1) - colX(m.c0), h: rowY(m.r1 + 1) - rowY(m.r0) };
}

function placeEditor() {
  const b = curBox();
  editor.style.left = `${b.x}px`;
  editor.style.top = `${b.y}px`;
  editor.style.height = `${b.h + 1}px`;
  validation.place();
}

function syncBar() {
  syncFxButtons();
  syncFormatPicker();
  syncTools();
  if (!edit) bar.value = inputAt(homeCell());
  // Say why, when xlsx-base can't calculate the selected formula (a function it lacks).
  const note = edit ? '' : engine.note(active, cur.r, cur.c);
  if (note) status(note);
}

/** Scroll a cell (its whole merged area) into view, clear of the frozen panes. Frozen cells are always in view. */
function ensureVisible(p: Pos) {
  const m = cellRect(mergesOf(active), p);
  const [fr, fc] = frozen();
  const [fx, fy] = frozenPx();
  const x = colX(m.c0);
  const w = colX(m.c1 + 1) - x;
  const y = rowY(m.r0);
  const h = rowY(m.r1 + 1) - y;
  if (m.c0 >= fc) {
    if (x < scroller.scrollLeft + fx) scroller.scrollLeft = x - fx;
    else if (x + w > scroller.scrollLeft + scroller.clientWidth) scroller.scrollLeft = x + w - scroller.clientWidth;
  }
  if (m.r0 >= fr) {
    if (y < scroller.scrollTop + fy) scroller.scrollTop = y - fy;
    else if (y + h > scroller.scrollTop + scroller.clientHeight) scroller.scrollTop = y + h - scroller.clientHeight;
  }
}

/** Redraw after the selection changed; `scroll` brings `to` (the cell that moved) into view. */
function afterMove(scroll = true, to: Pos = cur) {
  syncBar();
  drawSelection();
  if (scroll) ensureVisible(to);
  render();
  pivots?.update();
}

scroller.addEventListener('scroll', () => {
  colIn.style.transform = `translateX(${-scroller.scrollLeft}px)`;
  rowIn.style.transform = `translateY(${-scroller.scrollTop}px)`;
  // An active cell in a frozen pane stays put on screen, so its editor follows the scroll.
  const [fr, fc] = frozen();
  if (cur.r < fr || cur.c < fc) {
    placeEditor();
    if (edit) drawRefs();
  }
  schedule();
});
window.addEventListener('resize', schedule);

// ---- Changing cells ----------------------------------------------------

// TODAY and NOW move on: when the tab comes back into view, and each minute while it's open.
function tick() {
  if (document.hidden) return;
  const changes = engine.setClock(nowSerial());
  if (changes.length) {
    absorb(changes);
    render();
  }
}
document.addEventListener('visibilitychange', tick);
setInterval(tick, 60_000);

function absorb(changes: Change[]) {
  for (const ch of changes) {
    if (ch.k === '') shown.delete(kk(ch.s, ch.r, ch.c));
    else shown.set(kk(ch.s, ch.r, ch.c), { d: ch.d, k: ch.k, color: ch.color });
  }
}

// ---- Operations: the one way the workbook changes --------------------------
//
// Every edit is made as operations (ops.ts): `commit` applies them settled
// and hands what it applied to `onLocalOps` listeners (the multiplayer
// client sends them on). Someone else's arrive through `applyRemote`. Both
// refresh the grid's copies (`inputs`, `fmts`, `styles`, lines, views, tabs)
// from what the operations touched, so the two paths can't drift apart.

const opListeners: ((ops: Op[]) => void)[] = [];

/** Be told the settled operations of every local edit, in order. */
export function onLocalOps(fn: (ops: Op[]) => void) {
  opListeners.push(fn);
}

/** Apply a local edit. Returns the operations as applied (settled), or null after showing why it failed. */
function commit(ops: Op[]): Op[] | null {
  if (!ops.length) return [];
  const res = engine.applyOps(ops, true);
  if (!res.ok) {
    // Operations before the failing one may have landed: show what the engine has.
    refreshFrom(ops, []);
    status(res.error, true);
    return null;
  }
  refreshFrom(res.ops, res.changes);
  for (const fn of opListeners) fn(res.ops);
  return res.ops;
}

/**
 * Someone else's operations, already settled and in the server's order.
 * Returns false if they didn't apply (the caller resyncs from a snapshot).
 */
export function applyRemote(ops: Op[]): boolean {
  // Someone else's insert or delete above or left of the selection moves it
  // with its cells, so the next keystroke lands where the person was looking.
  for (const o of ops) {
    cur = movedBy(o, active, cur);
    anchor = movedBy(o, active, anchor);
  }
  const res = engine.applyOps(ops, false);
  refreshFrom(ops, res.ok ? res.changes : []);
  if (!sheetList.some(([id]) => id === active)) showSheetAfterDelete(-1);
  renderTabs();
  afterMove(false);
  save();
  return res.ok;
}

// For checking in the browser (dev builds only): watch what each edit sends, and play someone else's edits.
if (import.meta.env.DEV) Object.assign(window, { xlsxBase: { onLocalOps, applyRemote, snapshot: () => engine.snapshotOps() } });

/** Bring the grid's copies of the workbook up to date with what `ops` touched. */
function refreshFrom(ops: Op[], changes: Change[]) {
  let formulasMoved = false;
  // Inserts, deletes and renames move rules too, so any operation may have changed them.
  cf.invalidate();
  pivots?.invalidate();
  for (const o of ops) {
    switch (o.op) {
      case 'create_pivot':
      case 'set_pivot':
      case 'refresh_pivot':
      case 'delete_pivot': {
        // A pivot rewrites a block of cells: reread its sheet.
        const sheet = (o.pivot as PivotModel | undefined)?.sheet ?? (o.sheet as number);
        reloadSheet(sheet);
        break;
      }
      case 'set_cells':
      case 'set_formats':
      case 'set_styles': {
        const { sheet, cells } = o as Extract<Op, { op: 'set_cells' }>;
        for (const [r, c] of cells) syncCell(sheet, r, c);
        break;
      }
      case 'insert':
      case 'delete': {
        const { sheet } = o as Extract<Op, { op: 'insert' }>;
        reloadSheet(sheet);
        readLines(sheet);
        formulasMoved = true;
        break;
      }
      case 'set_sizes':
      case 'set_hidden':
      case 'set_filter':
      case 'set_default_size':
        readLines((o as Extract<Op, { op: 'set_sizes' }>).sheet);
        break;
      case 'merge':
      case 'unmerge':
      case 'set_merges':
      case 'set_frozen':
        readView((o as Extract<Op, { op: 'merge' }>).sheet);
        break;
      case 'set_validations':
      case 'restore_names':
        // The arrow, input message and circles are drawn from the engine's rules on the next move or render.
        break;
      case 'add_sheet':
        readLines((o as Extract<Op, { op: 'add_sheet' }>).id);
        sheetList = engine.sheets();
        break;
      case 'delete_sheet': {
        const id = (o as Extract<Op, { op: 'delete_sheet' }>).id;
        for (const m of [inputs, fmts, styles, shown] as Map<number, unknown>[]) {
          for (const k of [...m.keys()]) if (unkey(k).s === id) m.delete(k);
        }
        views.delete(id);
        sheetViews.delete(id);
        sheetList = engine.sheets();
        formulasMoved = true;
        break;
      }
      case 'rename_sheet':
      case 'move_sheet':
        sheetList = engine.sheets();
        formulasMoved = true;
        break;
      case 'set_cond_formats':
        // Drawn from the engine at the next render (cf.invalidate above).
        break;
      case 'restore_sheets':
        // A snapshot replaced the whole workbook (joining a shared document, or resyncing).
        for (const m of [inputs, fmts, styles, shown] as Map<number, unknown>[]) m.clear();
        views.clear();
        sheetViews.clear();
        sheetList = engine.sheets();
        for (const [id] of sheetList) {
          reloadSheet(id);
          readLines(id);
        }
        chartsDirty = true;
        break;
      default:
        // Kinds this grid doesn't draw yet still change the engine's workbook.
        break;
    }
  }
  // After reloads, which redraw whole sheets from scratch.
  absorb(changes);
  // Charts read cells, lines and sheet names: any edit may change them.
  if (ops.length) chartsDirty = true;
  // Formulas elsewhere were rewritten (a sheet renamed or deleted, lines moved): reread their text.
  if (formulasMoved) for (const ch of changes) syncCell(ch.s, ch.r, ch.c);
  if (ops.some((o) => ['set_sizes', 'set_hidden', 'set_filter', 'set_default_size', 'insert', 'delete', 'restore_sheets'].includes(o.op))) {
    layoutCols();
    layoutRows();
  }
}

/** Reread every cell of a sheet (after its rows or columns moved). */
function reloadSheet(s: number) {
  for (const m of [inputs, fmts, styles, shown] as Map<number, unknown>[]) {
    for (const k of [...m.keys()]) if (unkey(k).s === s) m.delete(k);
  }
  for (const [r, c, input, fmt, style, d, k, color] of engine.sheetCells(s)) {
    const at = kk(s, r, c);
    if (input) inputs.set(at, input);
    if (fmt && fmt !== 'General') fmts.set(at, fmt);
    if (style && style !== '{}') styles.set(at, style);
    if (k !== '') shown.set(at, { d, k, color });
  }
}

/** Reread a cell's stored input and format, and keep empty room past it. */
function syncCell(s: number, r: number, c: number) {
  const k = kk(s, r, c);
  const input = engine.input(s, r, c);
  if (input) inputs.set(k, input);
  else inputs.delete(k);
  const fmt = engine.format(s, r, c);
  if (fmt && fmt !== 'General') fmts.set(k, fmt);
  else fmts.delete(k);
  const style = engine.style(s, r, c);
  if (style && style !== '{}') styles.set(k, style);
  else styles.delete(k);
  if (s === active && input && (r + 100 > ROWS || c + 6 > COLS)) resize(Math.max(ROWS, r + 100), Math.max(COLS, c + 6));
}

/**
 * The one way cells change: set inputs and/or formats, recalculate once, and
 * record an undo step (unless `record` is false). `infer` lets typed entries
 * such as `12%` or a date set a General cell's format, as typing does in Excel.
 */
function change(targets: Target[], { record = true, infer = false, fit = true } = {}): CellStep {
  const before = new Map<number, CellState>();
  const bySheet = new Map<number, { fmt: Entry[]; input: Entry[]; style: Entry[] }>();
  for (const t of targets) {
    const s = t.s ?? active;
    const k = kk(s, t.r, t.c);
    before.set(k, stateAt(s, t.r, t.c));
    const group = bySheet.get(s) ?? { fmt: [], input: [], style: [] };
    bySheet.set(s, group);
    if (t.fmt !== undefined && t.fmt !== (fmts.get(k) ?? '')) group.fmt.push({ r: t.r, c: t.c, input: t.fmt });
    if (t.input !== undefined && t.input !== (inputs.get(k) ?? '')) group.input.push({ r: t.r, c: t.c, input: t.input });
    if (t.style !== undefined && t.style !== (styles.get(k) ?? '')) group.style.push({ r: t.r, c: t.c, input: t.style });
  }
  if ([...bySheet.values()].every((g) => !g.fmt.length && !g.input.length && !g.style.length)) return [];
  const ops: Op[] = [];
  const cellsOf = (es: Entry[]) => es.map((e): [number, number, string] => [e.r, e.c, e.input]);
  for (const [s, g] of bySheet) {
    if (g.style.length) ops.push(op({ op: 'set_styles', sheet: s, cells: cellsOf(g.style) }));
    // Formats first, so a value typed into an already formatted cell keeps that format.
    if (g.fmt.length) ops.push(op({ op: 'set_formats', sheet: s, cells: cellsOf(g.fmt) }));
    if (g.input.length) ops.push(op({ op: 'set_cells', sheet: s, cells: cellsOf(g.input), infer }));
  }
  if (!commit(ops)) return [];
  const step: CellStep = [];
  for (const [k, b] of before) {
    const { s, r, c } = unkey(k);
    syncCell(s, r, c);
    const after = stateAt(s, r, c);
    if (after.input !== b.input || after.fmt !== b.fmt || after.style !== b.style) step.push({ s, r, c, before: b, after });
  }
  if (record && step.length) {
    undos.push(step);
    redos.length = 0;
  }
  // Rows on automatic height follow their wrapped text (undoing the text refits them too).
  const touched = new Set(step.filter((x) => x.s === active).map((x) => x.r));
  if (fit && touched.size) fitRows([...touched]);
  syncBar();
  syncFormatPicker();
  render();
  save();
  return step;
}

/** Set inputs only. */
function apply(entries: Entry[], record = true, infer = false) {
  change(entries, { record, infer });
}

function history(from: Step[], to: Step[], back: boolean) {
  const step = from.pop();
  if (!step) return;
  if ('pivot' in step) {
    pivots?.undo(step, back);
    to.push(step);
    return;
  }
  if ('rules' in step) {
    if (step.s !== active) switchSheet(step.s);
    validation.setRules(step.s, back ? step.rules[0] : step.rules[1]);
    to.push(step);
    afterMove(false);
    save();
    return;
  }
  if ('cond' in step) {
    if (step.s !== active) switchSheet(step.s);
    cf.set(back ? step.cond[0] : step.cond[1], step.s, false);
    to.push(step);
    return;
  }
  if ('chart' in step) {
    const { s, before, after } = step.chart;
    if (s !== active) switchSheet(s);
    const want = back ? before : after;
    const id = (before ?? after)!.id;
    // Ask the engine, not the layer: it rereads only on the next frame.
    const now = engine.charts(s).find((c) => c.id === id) ?? null;
    if (commit(opsBetween(s, now, want))) to.push(step);
    charts.refresh();
    charts.select(want ? id : null);
    return;
  }
  if ('merges' in step) {
    if (step.s !== active) switchSheet(step.s);
    commit(mergeOps(step.s, back ? step.merges[0] : step.merges[1]));
    if (step.cells.length) change(step.cells.map((x) => ({ s: x.s, r: x.r, c: x.c, ...(back ? x.before : x.after) })), { record: false });
    to.push(step);
    afterMove(false);
    save();
    return;
  }
  if ('items' in step) {
    if (step.s !== active) switchSheet(step.s);
    applyLines(step.s, step.axis, step.items.map(([i, before, after]) => [i, back ? before : after]));
    to.push(step);
    return;
  }
  if (!Array.isArray(step)) {
    if (step.s !== active) switchSheet(step.s);
    // Undo removes the inserted (still empty) rows; redo puts them back.
    if (restructure(step.axis, step.at, step.count, !back, false)) to.push(step);
    return;
  }
  // Show the sheet the step changed.
  if (step[0].s !== active) switchSheet(step[0].s);
  change(step.map((x) => ({ s: x.s, r: x.r, c: x.c, ...(back ? x.before : x.after) })), { record: false });
  to.push(step);
  const rs = step.map((s) => s.r);
  const cs = step.map((s) => s.c);
  cur = { r: Math.min(...rs), c: Math.min(...cs) };
  anchor = { r: Math.max(...rs), c: Math.max(...cs) };
  afterMove();
}

function clearSelection() {
  const s = sel();
  const entries: Entry[] = [];
  for (const k of inputs.keys()) {
    const p = unkey(k);
    if (p.s === active && p.r >= s.r0 && p.r <= s.r1 && p.c >= s.c0 && p.c <= s.c1) entries.push({ r: p.r, c: p.c, input: '' });
  }
  apply(entries);
}

/** Cmd+D / Cmd+R: copy the first row (or column) of the selection across it, shifting formulas. */
function fill(down: boolean) {
  const s = sel();
  const entries: Target[] = [];
  if (down) {
    const src = s.r0 === s.r1 ? s.r0 - 1 : s.r0;
    if (src < 0) return;
    for (let c = s.c0; c <= s.c1; c++) {
      const from = stateOf(src, c);
      for (let r = src + 1; r <= s.r1; r++) entries.push({ r, c, input: engine.shift(from.input, r - src, 0), fmt: from.fmt, style: from.style });
    }
  } else {
    const src = s.c0 === s.c1 ? s.c0 - 1 : s.c0;
    if (src < 0) return;
    for (let r = s.r0; r <= s.r1; r++) {
      const from = stateOf(r, src);
      for (let c = src + 1; c <= s.c1; c++) entries.push({ r, c, input: engine.shift(from.input, 0, c - src), fmt: from.fmt, style: from.style });
    }
  }
  change(entries);
}

// ---- Editing -----------------------------------------------------------

function fitEditor() {
  editor.style.width = `${curBox().w + 1}px`;
  if (editor.scrollWidth > editor.clientWidth) editor.style.width = `${editor.scrollWidth + 12}px`;
}

function startEdit(mode: Edit['mode'], text: string) {
  // Typing into a merged area edits its top-left cell.
  cur = homeCell();
  edit = { mode, where: 'cell', s: active };
  anchor = cur;
  drawSelection();
  ensureVisible(cur);
  placeEditor();
  // Leave the value alone if it's already there, so an input method mid-composition isn't disturbed.
  if (editor.value !== text) editor.value = text;
  editor.classList.remove('idle');
  fitEditor();
  if (document.activeElement !== editor) editor.focus({ preventScroll: true });
  editor.setSelectionRange(text.length, text.length);
  bar.value = text;
  drawRefs();
  syncFxButtons();
}

function endEdit() {
  const home = edit?.s;
  edit = null;
  point = null;
  pointDrag = false;
  // Pointing may have left another sheet on screen.
  if (home !== undefined && home !== active) showSheet(home);
  drawRefs();
  editor.classList.add('idle');
  editor.value = '';
  editor.style.width = `${curBox().w + 1}px`;
  placeEditor();
  focusGrid();
  syncBar();
}

function commitEdit(dr = 0, dc = 0) {
  if (!edit) return;
  const text = edit.where === 'cell' ? editor.value : bar.value;
  const s = edit.s;
  const at = { ...cur };
  endEdit();
  // An entry the cell's data validation rejects waits for the alert's answer.
  const verdict = validation.vet(s, at.r, at.c, text);
  if (verdict) {
    void verdict.then((v) => {
      const here = active === s && cur.r === at.r && cur.c === at.c;
      if (v === 'accept') {
        change([{ s, r: at.r, c: at.c, input: text }], { infer: true });
        if (here && (dr || dc)) move(dr, dc, false);
        focusGrid();
      } else if (v === 'retry' && here) {
        // Excel reopens the entry with its text selected.
        startEdit('edit', text);
        editor.select();
      } else focusGrid();
    });
    return;
  }
  apply([{ r: cur.r, c: cur.c, input: text }], true, true);
  if (dr || dc) move(dr, dc, false);
}

/** One step from `i` along an axis, skipping hidden lines, as Excel's arrow keys do. */
function stepLine(axis: Axis, i: number, d: number): number {
  if (!d) return i;
  const n = axis === 'rows' ? ROWS : COLS;
  let j = i + d;
  while (j >= 0 && j < n && isHidden(axis, j)) j += d;
  return j >= 0 && j < n ? j : i;
}

/** Arrow keys: one cell, skipping hidden lines; a merged area counts as one cell, as in Excel. */
function move(dr: number, dc: number, extend: boolean) {
  const merges = mergesOf(active);
  // Extending moves the selection's far corner; the active cell stays.
  const end = extend ? anchor : cur;
  const from = stepOrigin(merges, end, Math.sign(dr), Math.sign(dc));
  const to = { r: stepLine('rows', from.r, Math.sign(dr)), c: stepLine('cols', from.c, Math.sign(dc)) };
  // At the sheet's edge there's nowhere to go.
  const next = to.r !== from.r || to.c !== from.c ? to : end;
  if (extend) anchor = next;
  else cur = anchor = home(merges, next);
  afterMove(true, anchor);
}

/** Cmd+arrow: jump to the edge of the data, or of the sheet. */
function jump(dr: number, dc: number, extend: boolean) {
  const filled = (r: number, c: number) => inputs.has(key(r, c));
  let { r, c } = extend ? anchor : cur;
  const inside = (r: number, c: number) => r >= 0 && r < ROWS && c >= 0 && c < COLS;
  const next = () => [r + dr, c + dc] as const;
  if (filled(r, c) && inside(...next()) && filled(...next())) {
    while (inside(...next()) && filled(...next())) [r, c] = next();
  } else {
    [r, c] = next();
    while (inside(r, c) && !filled(r, c) && inside(...next())) [r, c] = next();
  }
  anchor = { r: clamp(r, 0, ROWS - 1), c: clamp(c, 0, COLS - 1) };
  if (!extend) cur = anchor;
  afterMove(true, anchor);
}

const ARROWS: Record<string, [number, number]> = {
  ArrowUp: [-1, 0],
  ArrowDown: [1, 0],
  ArrowLeft: [0, -1],
  ArrowRight: [0, 1],
};

/** Keys while a cell is selected but not being edited. */
function gridKey(e: KeyboardEvent, fromEditor: boolean) {
  if (validation.key(e)) return e.preventDefault();
  if (charts.key(e)) return e.preventDefault();
  const arrow = ARROWS[e.key];
  // AutoSum: ⌘⇧T on a Mac, Alt+= on Windows, as in Excel.
  if ((((e.metaKey || e.ctrlKey) && e.shiftKey && e.key.toLowerCase() === 't') || (e.altKey && e.code === 'Equal'))) {
    e.preventDefault();
    return autoSum();
  }
  if (e.metaKey || e.ctrlKey) {
    const k = e.key.toLowerCase();
    if (k === '1' && !e.shiftKey) {
      e.preventDefault();
      if (edit) commitEdit();
      return formatCells.open();
    }
    if (k === 'l' && e.shiftKey) {
      e.preventDefault();
      return toggleFilter();
    }
    if (k === 'f' && !e.shiftKey) {
      e.preventDefault();
      return openFind();
    }
    if (k === 'z') history(e.shiftKey ? redos : undos, e.shiftKey ? undos : redos, !e.shiftKey);
    else if (k === 'y') history(redos, undos, false);
    else if (e.key === 'PageDown' || e.key === 'PageUp') stepSheet(e.key === 'PageDown' ? 1 : -1);
    else if (k === 'd') fill(true);
    else if ((k === 'b' || k === 'i' || k === 'u') && !e.shiftKey) toggleFlag(k);
    else if ((k === 'x' && e.shiftKey && e.metaKey) || (e.code === 'Digit5' && e.ctrlKey)) toggleFlag('s');
    else if (e.key === '+' || (e.key === '=' && e.shiftKey)) lineShortcut(true);
    else if (e.code === 'Digit9' || e.code === 'Digit0') {
      // Ctrl+9 hides the selection's rows, Ctrl+0 its columns; with Shift, they show them again.
      const s = sel();
      if (e.code === 'Digit9') setLinesHidden('rows', s.r0, s.r1 - s.r0 + 1, !e.shiftKey);
      else setLinesHidden('cols', s.c0, s.c1 - s.c0 + 1, !e.shiftKey);
    }
    else if (e.key === '-') lineShortcut(false);
    else if (k === 'r') fill(false);
    else if (k === 'a') {
      anchor = { r: ROWS - 1, c: COLS - 1 };
      cur = { r: 0, c: 0 };
      afterMove(false);
    } else if (arrow) jump(arrow[0], arrow[1], e.shiftKey);
    else return; // copy, cut and paste arrive as clipboard events
    e.preventDefault();
    return;
  }
  if (arrow) move(arrow[0], arrow[1], e.shiftKey);
  else if (e.key === 'Enter') move(e.shiftKey ? -1 : 1, 0, false);
  else if (e.key === 'Tab') move(0, e.shiftKey ? -1 : 1, false);
  else if (e.key === 'F2') startEdit('edit', inputAt(homeCell()));
  else if (e.key === 'Backspace' || e.key === 'Delete') clearSelection();
  else if (e.key === 'Escape') {
    anchor = cur;
    drawSelection();
    render();
  } else if (e.key.length === 1 && !fromEditor) startEdit('enter', e.key);
  else return; // In the editor, typed text arrives as an input event instead.
  e.preventDefault();
}

scroller.addEventListener('keydown', (e) => {
  if (!edit && e.target === scroller) gridKey(e, false);
});

editor.addEventListener('keydown', (e) => {
  e.stopPropagation();
  if (!edit) return gridKey(e, true);
  const arrow = ARROWS[e.key];
  if (e.key === 'Enter') commitEdit(e.shiftKey ? -1 : 1, 0);
  else if (e.key === 'Tab') commitEdit(0, e.shiftKey ? -1 : 1);
  else if (e.key === 'Escape') endEdit();
  else if (pointKey(e)) {
    // Moved the pointing outline.
  }
  // Typed straight into a cell, arrows finish the entry and move, as in Excel.
  else if (arrow && edit?.mode === 'enter' && !editor.value.startsWith('=')) commitEdit(arrow[0], arrow[1]);
  else return;
  e.preventDefault();
});
editor.addEventListener('input', () => {
  if (!edit) return startEdit('enter', editor.value);
  point = null; // typing ends point mode
  bar.value = editor.value;
  fitEditor();
  drawRefs();
});
editor.addEventListener('blur', () => {
  if (edit?.where === 'cell') commitEdit();
});

bar.addEventListener('focus', () => {
  if (edit) return;
  cur = homeCell();
  edit = { mode: 'edit', where: 'bar', s: active };
  syncFxButtons();
  anchor = cur;
  drawSelection();
  render();
  bar.value = inputAt(cur);
  drawRefs();
});
bar.addEventListener('input', () => {
  if (edit?.where !== 'bar') return;
  point = null;
  drawRefs();
});
bar.addEventListener('keydown', (e) => {
  if (edit?.where !== 'bar') return;
  if (e.key === 'Enter') commitEdit(e.shiftKey ? -1 : 1, 0);
  else if (e.key === 'Tab') commitEdit(0, e.shiftKey ? -1 : 1);
  else if (e.key === 'Escape') endEdit();
  else if (pointKey(e)) {
    // Moved the pointing outline.
  }
  else return;
  e.preventDefault();
});
bar.addEventListener('blur', () => {
  if (edit?.where === 'bar') commitEdit();
});

// ---- Point mode ----------------------------------------------------------
// While typing a formula, clicking, dragging or arrowing over cells writes
// their reference at the caret, as Excel's "Point" mode does. Each reference
// in the formula is outlined on the grid, and coloured in the cell editor.

const refsEl = $('refs');
const pointEl = $('point');
const mirrorEl = $('mirror');
/** Colours cycle, as in Excel; the same reference keeps one colour. */
const REF_COLORS = 7;

/** The reference pointing wrote: its span in the edit's text and the cells it covers. */
let point: { start: number; end: number; s: number; anchor: Pos; cur: Pos } | null = null;
let pointDrag = false;
let composing = false;

/** The input holding the edit's text. */
const field = () => (edit?.where === 'bar' ? bar : editor);
const isFormulaEdit = () => !!edit && field().value.startsWith('=');
const caretOf = (f: HTMLInputElement) => (f.selectionStart === f.selectionEnd ? (f.selectionStart ?? -1) : -1);
/** The pointed reference, if the caret still sits just after it (so pointing again replaces it). */
const livePoint = () => (point && caretOf(field()) === point.end ? point : null);

/** Whether a click or arrow would point now. */
function canPoint(): boolean {
  if (!edit || composing) return false;
  return !!livePoint() || canInsertRef(field().value, caretOf(field()));
}

const sheetName = (id: number) => sheetList.find(([sid]) => sid === id)?.[1] ?? '';
const sheetIdOf = (name: string) => sheetList.find(([, n]) => n.toLowerCase() === name.toLowerCase())?.[0] ?? -1;

/** Write the reference for anchor..to at the caret, replacing the one pointing wrote last. */
function pointTo(from: Pos, to: Pos) {
  const f = field();
  const live = livePoint();
  const caret = caretOf(f);
  const start = live ? live.start : caret;
  const end = live ? live.end : caret;
  const text = refText({ r0: from.r, c0: from.c, r1: to.r, c1: to.c }, active === edit!.s ? null : sheetName(active));
  f.value = f.value.slice(0, start) + text + f.value.slice(end);
  point = { start, end: start + text.length, s: active, anchor: from, cur: to };
  f.setSelectionRange(point.end, point.end);
  if (f === editor) {
    bar.value = editor.value;
    fitEditor();
  }
  drawRefs();
}

/**
 * Arrows point when a reference can go at the caret: in Enter mode (typing
 * into the cell), or after a click has started pointing. In Edit mode (F2,
 * double-click) they move the caret, as in Excel.
 */
function pointKey(e: KeyboardEvent): boolean {
  const arrow = ARROWS[e.key];
  if (!arrow || e.metaKey || e.ctrlKey || e.altKey || !isFormulaEdit() || !canPoint()) return false;
  const live = livePoint();
  if (!live && edit!.mode !== 'enter') return false;
  const from = live ? live.cur : cur;
  const to = { r: clamp(from.r + arrow[0], 0, ROWS - 1), c: clamp(from.c + arrow[1], 0, COLS - 1) };
  pointTo(e.shiftKey ? (live ? live.anchor : cur) : to, to);
  ensureVisible(to);
  return true;
}

/**
 * Show another sheet while typing a formula, so its cells can be pointed at.
 * The in-cell editor stays with the edited cell, so the formula bar carries
 * the edit meanwhile, and hands it back on returning to the cell's sheet.
 */
function pointSheet(id: number) {
  if (!edit || id === active) return;
  const move = (from: HTMLInputElement, to: HTMLInputElement, where: Edit['where']) => {
    const caret = from.selectionStart ?? from.value.length;
    to.value = from.value;
    edit!.where = where; // before the focus change, so the blur doesn't commit
    to.focus({ preventScroll: true });
    to.setSelectionRange(caret, caret);
  };
  if (edit.where === 'cell') {
    move(editor, bar, 'bar');
    editor.classList.add('idle');
    barCarried = true;
  }
  showSheet(id);
  if (id === edit.s && barCarried) {
    barCarried = false;
    editor.classList.remove('idle');
    placeEditor();
    move(bar, editor, 'cell');
    fitEditor();
  }
  drawRefs();
}
/** Whether the formula bar holds an edit that began in the cell. */
let barCarried = false;

/** Outline each reference on the grid, and colour its text in the cell editor. */
function drawRefs() {
  const text = edit ? field().value : '';
  const colors = new Map<string, number>();
  let boxes = '';
  let mirror = '';
  let last = 0;
  let pointColor = 0;
  for (const t of findRefs(text)) {
    const s = t.sheet === null ? edit!.s : sheetIdOf(t.sheet);
    const { r0, c0, r1, c1 } = t.rect;
    const id = `${s}:${r0}:${c0}:${r1}:${c1}`;
    let n = colors.get(id);
    if (n === undefined) colors.set(id, (n = colors.size % REF_COLORS));
    if (point && t.start === point.start) pointColor = n;
    if (s === active) {
      boxes += `<div class="ref ref${n}" style="left:${colX(c0)}px;top:${rowY(r0)}px;width:${colX(c1 + 1) - colX(c0) + 1}px;height:${rowY(r1 + 1) - rowY(r0) + 1}px"></div>`;
    }
    mirror += `${esc(text.slice(last, t.start))}<span class="ref${n}">${esc(text.slice(t.start, t.end))}</span>`;
    last = t.end;
  }
  refsEl.innerHTML = boxes;

  const p = edit && point?.s === active ? point : null;
  pointEl.hidden = !p;
  refsHtml = boxes;
  if (p) {
    pointEl.className = `ref${pointColor}`;
    const r = { r0: Math.min(p.anchor.r, p.cur.r), c0: Math.min(p.anchor.c, p.cur.c), r1: Math.max(p.anchor.r, p.cur.r), c1: Math.max(p.anchor.c, p.cur.c) };
    place(pointEl, r.r0, r.c0, r.r1 - r.r0 + 1, r.c1 - r.c0 + 1);
    refsHtml += box(`pin-point ref${pointColor}`, r);
  }
  drawPinDecor();

  // An <input> can't colour parts of its text, so a copy drawn over it shows the
  // colours while the input's own text turns transparent (caret and selection
  // still show). Not mid-composition, where the input method draws its own text.
  const colored = edit?.where === 'cell' && colors.size > 0 && !composing;
  editor.classList.toggle('colored', colored);
  mirrorEl.hidden = !colored;
  if (colored) {
    mirrorEl.innerHTML = mirror + esc(text.slice(last));
    for (const k of ['left', 'top', 'width', 'height'] as const) mirrorEl.style[k] = editor.style[k];
    mirrorEl.scrollLeft = editor.scrollLeft;
  }
}

editor.addEventListener('scroll', () => (mirrorEl.scrollLeft = editor.scrollLeft));
editor.addEventListener('compositionstart', () => {
  composing = true;
  drawRefs();
});
editor.addEventListener('compositionend', () => {
  composing = false;
  drawRefs();
});

// ---- Pointer -----------------------------------------------------------

function cellAt(e: PointerEvent | MouseEvent): Pos {
  const b = scroller.getBoundingClientRect();
  return {
    r: rowAt(sheetY(e.clientY - b.top - scroller.clientTop)),
    c: colAt(sheetX(e.clientX - b.left - scroller.clientLeft)),
  };
}

let dragging = false;
let tap: { x: number; y: number } | null = null;

scroller.addEventListener('pointerdown', (e) => {
  // A press on the cells (charts stop their own presses) leaves the selected chart.
  charts.select(null);
  // A pivot's filter button over a cell.
  if (pivots?.cellButton(e.target as HTMLElement)) {
    e.preventDefault();
    return;
  }
  if (e.target === editor || e.target === scroller || e.button !== 0) return;
  // Pointing needs the editor to keep focus, which touch taps don't allow, so it's mouse and pen only.
  if (e.pointerType !== 'touch' && canPoint()) {
    e.preventDefault();
    // A merged area is referred to by its top-left cell.
    const p = home(mergesOf(active), cellAt(e));
    pointTo(e.shiftKey && point ? point.anchor : p, p);
    pointDrag = true;
    scroller.setPointerCapture(e.pointerId);
    return;
  }
  // On another sheet, the edit only accepts references.
  if (edit && edit.s !== active) return e.preventDefault();
  if (edit) commitEdit();
  lastPointer = e.pointerType;
  if (e.pointerType === 'touch') {
    // Leave the gesture to scrolling; a tap selects on pointerup.
    tap = { x: e.clientX, y: e.clientY };
    return;
  }
  e.preventDefault();
  const p = cellAt(e);
  // Clicking anywhere in a merged area selects it, with its top-left cell active.
  if (e.shiftKey) anchor = p;
  else cur = anchor = home(mergesOf(active), p);
  dragging = true;
  scroller.setPointerCapture(e.pointerId);
  focusGrid();
  afterMove(false);
});
scroller.addEventListener('pointermove', (e) => {
  if (pointDrag && point) {
    const p = cellAt(e);
    if (p.r !== point.cur.r || p.c !== point.cur.c) pointTo(point.anchor, p);
    return;
  }
  if (!dragging) return;
  const p = cellAt(e);
  if (p.r !== anchor.r || p.c !== anchor.c) {
    anchor = p;
    afterMove(false);
  }
});
scroller.addEventListener('pointerup', (e) => {
  dragging = false;
  pointDrag = false;
  if (!tap) return;
  const moved = Math.hypot(e.clientX - tap.x, e.clientY - tap.y) > 8;
  tap = null;
  if (moved) return;
  const p = home(mergesOf(active), cellAt(e));
  const single = anchor.r === cur.r && anchor.c === cur.c;
  if (single && p.r === cur.r && p.c === cur.c) startEdit('edit', inputAt(homeCell())); // tap the active cell again to edit
  else {
    anchor = cur = p;
    focusGrid();
    afterMove(false);
  }
});
scroller.addEventListener('pointercancel', () => {
  dragging = false;
  pointDrag = false;
  tap = null;
});
scroller.addEventListener('dblclick', (e) => {
  if (e.target !== editor && !edit) startEdit('edit', inputAt(homeCell()));
});

/** The row or column index under the pointer in a header. */
function headerIndex(e: MouseEvent, isCol: boolean): number {
  const b = (isCol ? colHdr : rowHdr).getBoundingClientRect();
  return isCol ? colAt(sheetX(e.clientX - b.left)) : rowAt(sheetY(e.clientY - b.top));
}

/** Whole rows or columns selected, if the selection is exactly that. */
function wholeLines(): { axis: Axis; at: number; count: number } | null {
  const s = sel();
  if (s.c0 === 0 && s.c1 === COLS - 1 && !(s.r0 === 0 && s.r1 === ROWS - 1)) return { axis: 'rows', at: s.r0, count: s.r1 - s.r0 + 1 };
  if (s.r0 === 0 && s.r1 === ROWS - 1 && !(s.c0 === 0 && s.c1 === COLS - 1)) return { axis: 'cols', at: s.c0, count: s.c1 - s.c0 + 1 };
  return null;
}

/** Select whole lines from `start` to `end`; the active cell is the first cell of `start`, as in Excel. */
function selectLines(axis: Axis, end: number, start: number) {
  if (axis === 'cols') {
    cur = { r: 0, c: start };
    anchor = { r: ROWS - 1, c: end };
  } else {
    cur = { r: start, c: 0 };
    anchor = { r: end, c: COLS - 1 };
  }
}

let headerDrag: { axis: Axis; from: number } | null = null;
function headerDown(e: PointerEvent, isCol: boolean) {
  e.preventDefault();
  if (edit) commitEdit();
  lastPointer = e.pointerType;
  const axis: Axis = isCol ? 'cols' : 'rows';
  const i = headerIndex(e, isCol);
  const lines = wholeLines();
  const inside = lines?.axis === axis && i >= lines.at && i < lines.at + lines.count;
  // A right-click inside the selected rows keeps them, so the menu acts on all of them.
  if (e.button === 2 && inside) return;
  const from = e.shiftKey && lines?.axis === axis ? (axis === 'cols' ? cur.c : cur.r) : i;
  selectLines(axis, i, from);
  if (e.button === 0 && e.pointerType !== 'touch') {
    headerDrag = { axis, from };
    (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
  }
  focusGrid();
  afterMove(false);
}
function headerMove(e: PointerEvent, isCol: boolean) {
  if (!headerDrag || headerDrag.axis !== (isCol ? 'cols' : 'rows')) return;
  const i = headerIndex(e, isCol);
  const now = isCol ? anchor.c : anchor.r;
  if (i === now) return;
  selectLines(headerDrag.axis, i, headerDrag.from);
  afterMove(false);
}
for (const [el, isCol] of [[colHdr, true], [rowHdr, false]] as const) {
  el.addEventListener('pointermove', (e) => headerMove(e, isCol));
  el.addEventListener('pointerup', () => (headerDrag = null));
  el.addEventListener('contextmenu', (e) => {
    e.preventDefault();
    openLineMenu(e.clientX, e.clientY);
  });
  // Touch: hold a header for the menu.
  let hold = 0;
  el.addEventListener('pointerdown', (e) => {
    if (e.pointerType === 'touch') hold = window.setTimeout(() => openLineMenu(e.clientX, e.clientY), 500);
  });
  for (const ev of ['pointerup', 'pointercancel', 'pointerleave']) el.addEventListener(ev, () => clearTimeout(hold));
}
colHdr.addEventListener('pointerdown', (e) => {
  if (!startLineResize(e, 'cols')) headerDown(e, true);
});
rowHdr.addEventListener('pointerdown', (e) => {
  if (!startLineResize(e, 'rows')) headerDown(e, false);
});

// ---- Row heights, column widths, hidden lines ---------------------------

const lineVal = (s: number, axis: Axis, i: number): LineVal => {
  const l = engine.lines(s)[axis];
  return { size: l.runs.find(([a, z]) => i >= a && i <= z)?.[2] ?? null, hidden: l.hidden.includes(i) };
};

/** Set sizes (Excel's units for columns, points for rows; null: default) and hidden flags, then redraw. */
function applyLines(s: number, axis: Axis, items: [number, LineVal][]) {
  commit([
    op({ op: 'set_sizes', sheet: s, axis, sizes: items.map(([i, v]): [number, number | null] => [i, v.size]) }),
    op({ op: 'set_hidden', sheet: s, axis, lines: items.map(([i, v]): [number, boolean] => [i, v.hidden]) }),
  ]);
  if (s === active) {
    layoutCols();
    layoutRows();
    afterMove(false);
  }
  save();
}

// ---- Rows growing to fit wrapped text, as Excel's automatic row height ---------

/**
 * Rows whose height xlsx-base set to fit wrapped text (`sheet:row`): they shrink
 * back when the text no longer needs the room. A row given a height by hand
 * isn't in here and is left alone, as Excel leaves a custom height.
 */
const autoRows = new Set<string>();

/** The height in points row `r` of the active sheet needs for its wrapped cells, or null. */
function wrappedNeed(r: number, rowCells: Map<number, number[]>): number | null {
  let need = 0;
  const family = getComputedStyle(document.documentElement).getPropertyValue('--cell-font');
  for (const c of rowCells.get(r) ?? []) {
    const l = lookOf(styles.get(key(r, c)));
    const text = shown.get(key(r, c))?.d;
    if (!l.wrap || !text) continue;
    const pt = l.sz ?? BASE_PT;
    measure.font = `${l.i ? 'italic ' : ''}${l.b ? '700 ' : ''}${(pt * PX_PER_PT).toFixed(2)}px ${l.font ? `'${l.font}', ` : ''}${family}`;
    const m = cellRect(mergesOf(active), { r, c });
    // A merged cell wraps across its whole width (one row high only; taller merges aren't grown).
    const width = m.r0 === m.r1 ? colX(m.c1 + 1) - colX(m.c0) - 10 : 0;
    if (!width) continue;
    const lines = countLines(text, width, (t) => measure.measureText(t).width);
    // Excel gives each line of 11pt text 15pt, and scales with the font.
    need = Math.max(need, lines * pt * (15 / 11));
  }
  return need ? Math.round(need * 4) / 4 : null;
}

/** Grow or shrink rows on Excel's automatic height to fit their wrapped text. Not a step of its own for undo. */
function fitRows(rows: number[]) {
  if (!rows.length || rows.length > 2000) return;
  const want = new Set(rows);
  const rowCells = new Map<number, number[]>();
  for (const k of styles.keys()) {
    const p = unkey(k);
    if (p.s === active && want.has(p.r)) rowCells.set(p.r, [...(rowCells.get(p.r) ?? []), p.c]);
  }
  const l = engine.lines(active).rows;
  const def = l.default;
  const items: [number, LineVal][] = [];
  for (const r of want) {
    const size = l.runs.find(([a, z]) => r >= a && r <= z)?.[2] ?? null;
    const id = `${active}:${r}`;
    if ((size !== null && !autoRows.has(id)) || l.hidden.includes(r)) continue;
    const need = wrappedNeed(r, rowCells);
    const target = need !== null && need > def + 0.1 ? need : null;
    if (target === null) autoRows.delete(id);
    else autoRows.add(id);
    if (target !== size) items.push([r, { size: target, hidden: false }]);
  }
  if (items.length) applyLines(active, 'rows', items);
}

/** Rows of the active sheet with a wrapped cell in one of these columns. */
function wrappedRowsIn(cols: number[]): number[] {
  const set = new Set(cols);
  const rows = new Set<number>();
  for (const [k, json] of styles) {
    const p = unkey(k);
    if (p.s === active && set.has(p.c) && lookOf(json).wrap) rows.add(p.r);
  }
  return [...rows];
}

/** Change lines and record the change for undo. */
function changeLines(axis: Axis, items: [number, LineVal][]) {
  if (!items.length) return;
  // A row height set by hand is the person's: it no longer follows its text.
  if (axis === 'rows') for (const [i] of items) autoRows.delete(`${active}:${i}`);
  const step: LineStep = { s: active, axis, items: items.map(([i, v]) => [i, lineVal(active, axis, i), v]) };
  applyLines(active, axis, items);
  undos.push(step);
  redos.length = 0;
  // Narrower or wider columns rewrap their text.
  if (axis === 'cols') fitRows(wrappedRowsIn(items.map(([i]) => i)));
}

/** Excel's readouts: column widths in characters without padding; row heights in points. */
const chars = (px: number) => Math.max(0, Math.round(((px - 5) / 7) * 100) / 100);
const sizeToEngine = (axis: Axis, px: number) => (axis === 'cols' ? widthForPx(px) : heightForPx(px));

/** The line whose far edge (right, or bottom) is under the pointer in a header, if any. */
function edgeAt(e: PointerEvent | MouseEvent, axis: Axis): number | null {
  const isCol = axis === 'cols';
  const b = (isCol ? colHdr : rowHdr).getBoundingClientRect();
  const v = isCol ? sheetX(e.clientX - b.left) : sheetY(e.clientY - b.top);
  const slop = (e as PointerEvent).pointerType === 'touch' ? 10 : 4;
  const [at, start, size] = isCol ? [colAt, colX, colW] : [rowAt, rowY, rowH];
  const i = at(v);
  if (start(i + 1) - v <= slop) return i;
  // Just past an edge belongs to the line before it (skipping hidden ones, which have no width).
  let before = i - 1;
  while (before > 0 && size(before) === 0) before--;
  if (before >= 0 && v - start(i) <= slop) return before;
  return null;
}

/** Lines a resize applies to: all the selected whole rows or columns, if the dragged one is among them. */
function resizeGroup(axis: Axis, i: number): number[] {
  const lines = wholeLines();
  if (lines?.axis === axis && i >= lines.at && i < lines.at + lines.count) {
    return Array.from({ length: lines.count }, (_, k) => lines.at + k);
  }
  return [i];
}

let lineDrag: { axis: Axis; lines: number[]; start: number; startPx: number; px: number } | null = null;

function startLineResize(e: PointerEvent, axis: Axis): boolean {
  if (e.button !== 0) return false;
  const i = edgeAt(e, axis);
  if (i === null) return false;
  e.preventDefault();
  if (edit) commitEdit();
  const size = axis === 'cols' ? colW(i) : rowH(i);
  lineDrag = { axis, lines: resizeGroup(axis, i), start: axis === 'cols' ? e.clientX : e.clientY, startPx: size, px: size };
  (e.currentTarget as HTMLElement).setPointerCapture(e.pointerId);
  return true;
}

for (const [el, axis] of [[colHdr, 'cols'], [rowHdr, 'rows']] as const) {
  el.addEventListener('pointermove', (e) => {
    if (lineDrag?.axis === axis) {
      // Live: sizes change on screen; the engine is told once, on release.
      const px = Math.max(0, Math.round(lineDrag.startPx + (axis === 'cols' ? e.clientX : e.clientY) - lineDrag.start));
      if (px === lineDrag.px) return;
      lineDrag.px = px;
      const a = axisPx(active, axis);
      if (a) for (const i of lineDrag.lines) a.px.set(i, px);
      if (axis === 'cols') layoutCols();
      else layoutRows();
      drawSelection();
      render();
      status(axis === 'cols' ? `Width: ${chars(px)} (${px} pixels)` : `Height: ${heightForPx(px)} (${px} pixels)`);
      return;
    }
    el.style.cursor = !headerDrag && !lineDrag && edgeAt(e, axis) !== null ? (axis === 'cols' ? 'col-resize' : 'row-resize') : '';
  });
  el.addEventListener('pointerup', () => {
    const d = lineDrag;
    if (d?.axis !== axis) return;
    lineDrag = null;
    if (d.px === d.startPx) return;
    // Dragging to nothing hides the lines, as in Excel; the size they had is kept for unhiding.
    const items = d.lines.map((i): [number, LineVal] =>
      d.px === 0 ? [i, { size: lineVal(active, axis, i).size, hidden: true }] : [i, { size: sizeToEngine(axis, d.px), hidden: false }],
    );
    changeLines(axis, items);
    focusGrid();
  });
  el.addEventListener('pointercancel', () => {
    if (lineDrag?.axis !== axis) return;
    lineDrag = null;
    readLines(active);
    layoutCols();
    layoutRows();
    afterMove(false);
  });
  el.addEventListener('dblclick', (e) => {
    const i = edgeAt(e, axis);
    if (i !== null) autofit(axis, resizeGroup(axis, i));
  });
}

const measure = document.createElement('canvas').getContext('2d')!;

/**
 * Fit lines to their contents, as double-clicking a header edge does in
 * Excel. Columns fit their widest shown text; empty ones go back to the
 * default. Rows go back to Excel's automatic height, fitting wrapped text.
 */
function autofit(axis: Axis, lines: number[]) {
  if (axis === 'rows') {
    // Back to Excel's automatic height: the default, or what wrapped text needs.
    changeLines(axis, lines.map((r) => [r, { size: null, hidden: false }]));
    for (const r of lines) autoRows.add(`${active}:${r}`);
    return fitRows(lines);
  }
  const sample = cellsEl.querySelector('.cell') ?? cellsEl;
  measure.font = getComputedStyle(sample).font;
  const widest = new Map<number, number>();
  for (const [k, v] of shown) {
    const p = unkey(k);
    if (p.s !== active || !lines.includes(p.c) || !v.d) continue;
    widest.set(p.c, Math.max(widest.get(p.c) ?? 0, measure.measureText(v.d).width));
  }
  // 10px covers the cell's padding and gridline.
  changeLines(axis, lines.map((c) => {
    const t = widest.get(c);
    return [c, { size: t === undefined ? null : widthForPx(Math.ceil(t) + 10), hidden: false }];
  }));
}

/** Hide or show the selection's rows or columns (Ctrl+9 / Ctrl+0, with Shift to show). */
function setLinesHidden(axis: Axis, at: number, count: number, hidden: boolean) {
  const items: [number, LineVal][] = [];
  for (let i = at; i < at + count; i++) {
    if (isHidden(axis, i) !== hidden) items.push([i, { size: lineVal(active, axis, i).size, hidden }]);
  }
  if (hidden && items.length === (axis === 'rows' ? ROWS : COLS)) return status(`Can't hide every ${axis === 'rows' ? 'row' : 'column'}`, true);
  changeLines(axis, items);
  // The active cell moves off a hidden line, to the next shown one.
  const key = axis === 'rows' ? 'r' : 'c';
  if (isHidden(axis, cur[key])) {
    const next = stepLine(axis, cur[key], 1) === cur[key] ? stepLine(axis, cur[key], -1) : stepLine(axis, cur[key], 1);
    cur = { ...cur, [key]: next };
    anchor = cur;
    afterMove();
  }
}

// ---- Inserting and deleting rows and columns ---------------------------

/**
 * Insert or delete rows or columns on the active sheet. Everything moves, so
 * the sheet's cells are reread from the engine. Inserts can be undone;
 * deletes can't (formulas that pointed at deleted cells now say #REF!), so
 * they clear the undo history. Returns whether it worked.
 */
function restructure(axis: Axis, at: number, count: number, insert: boolean, record = true): boolean {
  if (edit) commitEdit();
  if (pivots?.blocksLines(active, axis, at, count, insert)) {
    status('We can’t make this change because it would affect a PivotTable. Move the PivotTable and try again.', true);
    return false;
  }
  if (!commit([op({ op: insert ? 'insert' : 'delete', sheet: active, axis, at, count })])) return false;
  if (!insert) forgetHistory();
  else if (record) {
    undos.push({ s: active, axis, at, count });
    redos.length = 0;
  }
  // Select what was inserted, or what took the deleted lines' place, as Excel does.
  const last = Math.min(at + count - 1, (axis === 'rows' ? MAX_ROWS : MAX_COLS) - 1);
  fitToContent();
  selectLines(axis, last, at);
  afterMove(false);
  save();
  return true;
}

const lineMenu = $('hdrmenu');
const plural = (n: number, one: string) => `${n} ${one}${n === 1 ? '' : 's'}`;
const lineNames = (axis: Axis, at: number, count: number) => {
  const name = (i: number) => (axis === 'rows' ? String(i + 1) : colName(i));
  return count === 1 ? name(at) : `${name(at)}–${name(at + count - 1)}`;
};

/** The menu for whole rows or columns, or (for any other selection) for the rows and columns it spans. */
function openLineMenu(x: number, y: number) {
  const s = sel();
  const lines = wholeLines();
  const spans = lines
    ? [lines]
    : [
        { axis: 'rows' as Axis, at: s.r0, count: s.r1 - s.r0 + 1 },
        { axis: 'cols' as Axis, at: s.c0, count: s.c1 - s.c0 + 1 },
      ];
  let html = '';
  for (const [i, { axis, at, count }] of spans.entries()) {
    if (i > 0) html += '<hr>';
    const unit = axis === 'rows' ? 'row' : 'column';
    const [before, after] = axis === 'rows' ? ['above', 'below'] : ['left', 'right'];
    const what = plural(count, unit);
    html +=
      `<button type="button" data-axis="${axis}" data-at="${at}" data-count="${count}" data-insert="1">Insert ${what} ${before}</button>` +
      `<button type="button" data-axis="${axis}" data-at="${at + count}" data-count="${count}" data-insert="1">Insert ${what} ${after}</button>` +
      `<button type="button" data-axis="${axis}" data-at="${at}" data-count="${count}" data-insert="0" class="danger">Delete ${unit}${count === 1 ? '' : 's'} ${lineNames(axis, at, count)}</button>` +
      `<button type="button" data-axis="${axis}" data-at="${at}" data-count="${count}" data-act="hide">Hide ${unit}${count === 1 ? '' : 's'}</button>`;
    // Unhide shows hidden lines inside the selection, so select across them first, as in Excel.
    let hiddenInside = false;
    for (let i = at; i < at + count && !hiddenInside; i++) hiddenInside = isHidden(axis, i);
    if (hiddenInside) {
      html += `<button type="button" data-axis="${axis}" data-at="${at}" data-count="${count}" data-act="unhide">Unhide ${unit}s</button>`;
    }
  }
  html += viewMenu(lines);
  if (!lines) html += validation.menuHtml();
  html += '<hr><button type="button" data-act="cf">Conditional formatting…</button>';
  if (!lines) html += '<button type="button" data-act="fmtcells">Format Cells…</button>';
  lineMenu.innerHTML = html;
  lineMenu.hidden = false;
  const box = lineMenu.getBoundingClientRect();
  lineMenu.style.left = `${clamp(x, 8, innerWidth - box.width - 8)}px`;
  lineMenu.style.top = `${clamp(y, 8, innerHeight - box.height - 8)}px`;
  lineMenu.querySelector('button')?.focus();
}
function closeLineMenu() {
  lineMenu.hidden = true;
}
lineMenu.addEventListener('click', (e) => {
  const b = (e.target as HTMLElement).closest<HTMLButtonElement>('button');
  if (!b) return;
  const where = lineMenu.getBoundingClientRect();
  closeLineMenu();
  const [axis, at, count] = [b.dataset.axis as Axis, Number(b.dataset.at), Number(b.dataset.count)];
  if (b.dataset.act?.startsWith('dv-')) return validation.menu(b.dataset.act);
  if (b.dataset.act === 'cf') return cf.openMenu(where.left, where.top);
  if (b.dataset.act === 'fmtcells') return formatCells.open();
  if (b.dataset.act === 'merge') mergeSelection();
  else if (b.dataset.act === 'unmerge') unmergeSelection();
  else if (b.dataset.act === 'freeze') freeze(Number(b.dataset.rows), Number(b.dataset.cols));
  else if (b.dataset.act === 'unfreeze') freeze(0, 0);
  else if (b.dataset.act === 'hide' || b.dataset.act === 'unhide') setLinesHidden(axis, at, count, b.dataset.act === 'hide');
  else restructure(axis, at, count, b.dataset.insert === '1');
  focusGrid();
});
lineMenu.addEventListener('keydown', (e) => {
  const items = [...lineMenu.querySelectorAll('button')];
  const i = items.indexOf(document.activeElement as HTMLButtonElement);
  if (e.key === 'Escape') {
    closeLineMenu();
    focusGrid();
  } else if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
    e.preventDefault();
    items[(i + (e.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length]?.focus();
  }
});
document.addEventListener('pointerdown', (e) => {
  if (!lineMenu.hidden && !lineMenu.contains(e.target as Node)) closeLineMenu();
});
// Right-clicking cells offers the same menu, for the rows and columns they span.
scroller.addEventListener('contextmenu', (e) => {
  if (e.target === editor) return;
  e.preventDefault();
  const p = cellAt(e);
  const s = sel();
  if (p.r < s.r0 || p.r > s.r1 || p.c < s.c0 || p.c > s.c1) {
    anchor = cur = p;
    afterMove(false);
  }
  openLineMenu(e.clientX, e.clientY);
});

/** The menu's merge and freeze items. Freezing pins the rows above and columns left of the active cell (or the selected lines), as in Excel. */
function viewMenu(lines: { axis: Axis; at: number; count: number } | null): string {
  let html = '';
  const merges = mergesOf(active);
  if (!lines) {
    const s = sel();
    const one = cellRect(merges, cur);
    const single = s.r0 === one.r0 && s.c0 === one.c0 && s.r1 === one.r1 && s.c1 === one.c1;
    // Nothing to merge in one plain cell, or in exactly one merged area.
    const plainCell = s.r0 === s.r1 && s.c0 === s.c1;
    if (!plainCell && !(single && within(merges, s).length)) html += `<button type="button" data-act="merge">Merge cells</button>`;
    if (within(merges, s).length) html += `<button type="button" data-act="unmerge">Unmerge cells</button>`;
  }
  const at = lines ? (lines.axis === 'rows' ? { r: lines.at, c: 0 } : { r: 0, c: lines.at }) : homeCell();
  if (at.r || at.c) {
    const what = [
      at.r ? (at.r === 1 ? 'row 1' : `rows 1–${at.r}`) : '',
      at.c ? (at.c === 1 ? 'column A' : `columns A–${colName(at.c - 1)}`) : '',
    ].filter(Boolean);
    html += `<button type="button" data-act="freeze" data-rows="${at.r}" data-cols="${at.c}">Freeze ${what.join(' and ')}</button>`;
  }
  const [fr, fc] = frozen();
  if (fr || fc) html += `<button type="button" data-act="unfreeze">Unfreeze panes</button>`;
  return html ? `<hr>${html}` : '';
}

/** Merge the selection into one cell. Excel keeps only the top-left value, so the others are cleared (undo brings them back). */
function mergeSelection() {
  const s = sel();
  const before = mergesOf(active);
  if (!commit([op({ op: 'merge', sheet: active, area: [s.r0, s.c0, s.r1, s.c1] })])) return;
  const clears: Target[] = [];
  for (const k of inputs.keys()) {
    const p = unkey(k);
    const inside = p.s === active && p.r >= s.r0 && p.r <= s.r1 && p.c >= s.c0 && p.c <= s.c1;
    if (inside && (p.r !== s.r0 || p.c !== s.c0)) clears.push({ r: p.r, c: p.c, input: '' });
  }
  const cells = change(clears, { record: false });
  undos.push({ s: active, merges: [before, mergesOf(active)], cells });
  redos.length = 0;
  if (cells.length) status('Merged: only the top-left value is kept, as in Excel');
  anchor = cur = { r: s.r0, c: s.c0 };
  afterMove(false);
  save();
}

function unmergeSelection() {
  const s = sel();
  const before = mergesOf(active);
  // The exact merged areas the selection touches, so someone else's merge made meanwhile is left alone.
  const areas = within(before, s);
  if (!areas.length || !commit([op({ op: 'unmerge', sheet: active, areas })])) return;
  undos.push({ s: active, merges: [before, mergesOf(active)], cells: [] });
  redos.length = 0;
  afterMove(false);
  save();
}

/**
 * Freeze the top `rows` rows and left `cols` columns (0, 0 unfreezes). xlsx-base
 * freezes from the top of the sheet, so the view scrolls back there first;
 * Excel instead freezes what's on screen. Not undoable, as in Excel.
 */
function freeze(rows: number, cols: number) {
  if (rowY(rows) > scroller.clientHeight * 0.75 || colX(cols) > scroller.clientWidth * 0.75) {
    return status("Those rows or columns wouldn't leave room to scroll; freeze fewer", true);
  }
  if (!commit([op({ op: 'set_frozen', sheet: active, rows, cols })])) return;
  scroller.scrollTo(0, 0);
  afterMove(false);
  save();
}

/** Ctrl+Shift+= inserts and Ctrl+- deletes the selected rows or columns, as in Excel; with cells selected, they open the menu. */
function lineShortcut(insert: boolean) {
  const lines = wholeLines();
  if (lines) {
    restructure(lines.axis, lines.at, lines.count, insert);
    return;
  }
  const r = cursorEl.getBoundingClientRect();
  openLineMenu(r.left, r.bottom);
}
$('corner').addEventListener('pointerdown', (e) => {
  e.preventDefault();
  if (edit) commitEdit();
  anchor = { r: ROWS - 1, c: COLS - 1 };
  cur = { r: 0, c: 0 };
  focusGrid();
  afterMove(false);
});

// ---- Clipboard ---------------------------------------------------------

/** What we last copied, so pasting it back shifts formulas instead of pasting values. */
let clip: { r0: number; c0: number; cells: CellState[][]; text: string } | null = null;

function copySelection(e: ClipboardEvent): boolean {
  if (edit || !gridFocused() || !e.clipboardData) return false;
  const s = sel();
  const cells: CellState[][] = [];
  const lines: string[] = [];
  for (let r = s.r0; r <= s.r1; r++) {
    const row: CellState[] = [];
    const shownRow: string[] = [];
    for (let c = s.c0; c <= s.c1; c++) {
      row.push(stateOf(r, c));
      shownRow.push(shown.get(key(r, c))?.d ?? '');
    }
    cells.push(row);
    lines.push(shownRow.join('\t'));
  }
  const text = lines.join('\n');
  clip = { r0: s.r0, c0: s.c0, cells, text };
  e.clipboardData.setData('text/plain', text);
  e.preventDefault();
  return true;
}

document.addEventListener('copy', (e) => void copySelection(e));
document.addEventListener('cut', (e) => {
  if (copySelection(e)) clearSelection();
});
document.addEventListener('paste', (e) => {
  if (edit || !gridFocused() || !e.clipboardData) return;
  e.preventDefault();
  const text = e.clipboardData.getData('text/plain');
  const s = sel();
  const own = clip && text === clip.text ? clip : null;
  // Our own copy brings formats and shifts formulas; text from elsewhere is read as if typed.
  const cells: CellState[][] = own
    ? own.cells
    : text.replace(/\r\n?/g, '\n').replace(/\n$/, '').split('\n').map((l) => l.split('\t').map((input) => ({ input, fmt: '', style: '' })));
  const entries: Target[] = [];
  cells.forEach((row, i) =>
    row.forEach((cell, j) => {
      const r = s.r0 + i;
      const c = s.c0 + j;
      if (r >= MAX_ROWS || c >= MAX_COLS) return;
      if (own) entries.push({ r, c, input: engine.shift(cell.input, s.r0 - own.r0, s.c0 - own.c0), fmt: cell.fmt, style: cell.style });
      else entries.push({ r, c, input: cell.input });
    }),
  );
  change(entries, { infer: !own });
  cur = { r: s.r0, c: s.c0 };
  anchor = {
    r: Math.min(ROWS - 1, s.r0 + cells.length - 1),
    c: Math.min(COLS - 1, s.c0 + Math.max(...cells.map((r) => r.length)) - 1),
  };
  afterMove(false);
});

// ---- Saving (this browser only) ----------------------------------------

/** Saves wait a moment so a burst of edits writes once; leaving the page writes at once. */
let saveTimer = 0;
function save() {
  clearTimeout(saveTimer);
  saveTimer = window.setTimeout(saveNow, 250);
}

function saveNow() {
  clearTimeout(saveTimer);
  saveTimer = 0;
  // A shared document lives on the server (and in this tab's IndexedDB copy),
  // never over the sheet this browser keeps for itself.
  if (isEmbedded) return;
  try {
    const keys = new Set([...inputs.keys(), ...fmts.keys(), ...styles.keys()]);
    const cells = [...keys].map((k) => {
      const p = unkey(k);
      const [fmt, style] = [fmts.get(k), styles.get(k)];
      const cell: (number | string)[] = [p.s, p.r, p.c, inputs.get(k) ?? ''];
      if (fmt || style) cell.push(fmt ?? '');
      if (style) cell.push(style);
      return cell;
    });
    // The row and column log lets export match moved cells to the opened file after a reload.
    const log = engine.structureLog();
    // Row heights, column widths and hidden lines per sheet, where any differ from Excel's defaults.
    const lines = sheetList
      .map(([id]): [number, Lines] => [id, engine.lines(id)])
      .filter(([, l]) =>
        (['rows', 'cols'] as Axis[]).some((a) => l[a].runs.length || l[a].hidden.length || l[a].default !== DEFAULT_SIZE[a]),
      );
    // Charts and other drawing objects, as the operations that add them.
    const savedCharts = sheetList.flatMap(([id]) => engine.charts(id).map(({ view: _v, ...chart }) => op({ op: 'add_chart', sheet: id, chart })));
    // Merged cells and frozen panes, for sheets that have either.
    const sheetViewList = sheetList
      .map(([id]): [number, SheetView] => [id, engine.sheetView(id)])
      .filter(([, v]) => v.merges.length || v.frozen[0] || v.frozen[1]);
    const dv = validation.state();
    // Conditional formats, for sheets that have any.
    const condList = sheetList.map(([id]): [number, CondRule[]] => [id, cf.rules(id)]).filter(([, r]) => r.length);
    const filterList = sheetList.flatMap(([id]): [number, AutoFilter][] => {
      const t = engine.call('auto_filter', [id]).out;
      return t ? [[id, JSON.parse(t) as AutoFilter]] : [];
    });
    // Pivot models; their cells are saved with the others.
    const pivotList = engine.pivots();
    localStorage.setItem(
      STORE,
      JSON.stringify({
        v: 2,
        sheets: sheetList,
        next: engine.nextSheet().id,
        active,
        cells,
        ...(log.length ? { log } : {}),
        ...(lines.length ? { lines } : {}),
        ...(sheetViewList.length ? { views: sheetViewList } : {}),
        // Data validation rules and the defined names their lists use.
        ...(dv ? { validation: dv } : {}),
        ...(condList.length ? { cond: condList } : {}),
        ...(filterList.length ? { filters: filterList } : {}),
        ...(autoRows.size ? { autoRows: [...autoRows].map((k) => k.split(':').map(Number) as [number, number]) } : {}),
        ...(savedCharts.length ? { charts: savedCharts } : {}),
        ...(pivotList.length ? { pivots: pivotList } : {}),
      }),
    );
  } catch {
    // Storage unavailable: the sheet just won't persist.
  }
}

window.addEventListener('pagehide', () => {
  if (saveTimer) saveNow();
});

function starter(): Target[] {
  const rows = [
    ['Road trip', 'Cost', 'People', 'Each'],
    ['Fuel', '180', '4', '=B2/C2'],
    ['Campsite', '96', '4', '=B3/C3'],
    ['Kayak hire', '75', '3', '=B4/C4'],
    ['Snacks', '42.5', '4', '=B5/C5'],
    ['Total', '=SUM(B2:B5)', '', '=SUM(D2:D5)'],
  ];
  const money = (c: number, r: number) => (c === 1 || c === 3) && r > 0;
  return rows.flatMap((row, r) =>
    row.map((input, c) => ({ s: 0, r, c, input, fmt: money(c, r) ? '$#,##0.00' : '' })).filter((e) => e.input),
  );
}

/** Excel's defaults: columns 8.43 characters (64 pixels) in its units, rows 15 points (20 pixels). */
const DEFAULT_SIZE: Record<Axis, number> = { cols: 9.140625, rows: 15 };

type Saved = {
  v: 2;
  sheets: SheetList;
  /** The id the next added sheet gets (deleted sheets' ids stay taken). Older saves lack it. */
  next?: number;
  active: number;
  cells: [number, number, number, string, string?, string?][];
  log?: StructEdit[];
  lines?: [number, Lines][];
  views?: [number, SheetView][];
  validation?: object;
  cond?: [number, CondRule[]][];
  /** Rows grown to fit wrapped text, which shrink back as it shortens (sheet, row). */
  autoRows?: [number, number][];
  /** Each sheet's AutoFilter, with the rows it hides. */
  filters?: [number, AutoFilter][];
  /** Charts, as `add_chart` operations. */
  charts?: Op[];
  pivots?: PivotModel[];
  /** Earlier saves: column widths only, as [sheet, default, runs]. */
  widths?: [number, number, [number, number, number][]][];
};

function load() {
  let saved: Saved | null = null;
  try {
    const raw = localStorage.getItem(STORE);
    if (raw) {
      const data = JSON.parse(raw);
      // Version 1 was a bare list of [row, col, input, fmt?] on one sheet.
      saved = Array.isArray(data)
        ? { v: 2, sheets: [[0, 'Sheet1']], active: 0, cells: data.map(([r, c, i, f]: [number, number, string, string?]) => [0, r, c, i, f]) }
        : (data as Saved);
    }
  } catch {
    saved = null;
  }
  if (saved) {
    engine.restoreSheets(saved.sheets, saved.next);
    engine.restoreStructureLog(saved.log ?? []);
    const expand = (runs: [number, number, number][]) =>
      runs.flatMap(([a, z, v]) => Array.from({ length: z - a + 1 }, (_, i): [number, number] => [a + i, v]));
    for (const [id, d, runs] of saved.widths ?? []) {
      engine.setDefaultSize(id, 'cols', d);
      engine.setSizes(id, 'cols', expand(runs));
    }
    for (const [id, l] of saved.lines ?? []) {
      for (const axis of ['rows', 'cols'] as Axis[]) {
        engine.setDefaultSize(id, axis, l[axis].default);
        engine.setSizes(id, axis, expand(l[axis].runs));
        engine.setHidden(id, axis, l[axis].hidden.map((i): [number, boolean] => [i, true]));
      }
    }
    for (const [id, v] of saved.views ?? []) {
      engine.setMerges(id, v.merges);
      engine.setFrozen(id, v.frozen[0], v.frozen[1]);
    }
    validation.restore(saved.validation);
    for (const [id, rules] of saved.cond ?? []) engine.setCondFormats(id, rules);
    cf.invalidate();
  }
  for (const [id] of engine.sheets()) readLines(id);
  sheetList = engine.sheets();
  active = saved && sheetList.some(([id]) => id === saved!.active) ? saved.active : sheetList[0][0];
  const targets: Target[] = saved
    ? saved.cells.map(([s, r, c, input, fmt, style]) => ({ s, r, c, input, fmt: fmt ?? '', style: style ?? '' }))
    : starter();
  // All sheets exist before any cell is set, so formulas across sheets resolve.
  // Restoring isn't an edit: rows keep the heights they were saved with.
  change(targets, { record: false, fit: false });
  autoRows.clear();
  for (const [s, r] of saved?.autoRows ?? []) autoRows.add(`${s}:${r}`);
  // Filters after the cells (their rows are part of them). Restoring isn't an edit to share, so it skips commit.
  if (saved?.filters?.length) {
    engine.applyOps(saved.filters.map(([sheet, filter]) => op({ op: 'set_filter', sheet, filter })), false);
    for (const [id] of saved.filters) readLines(id);
  }
  // Charts last, so their series read the cells. Restoring isn't an edit to share, so it skips commit.
  if (saved?.charts?.length && !engine.applyOps(saved.charts, false).ok) status('Some charts could not be restored', true);
  chartsDirty = true;
  // Pivots after their cells: typing over a pivot is refused, restoring too.
  if (saved?.pivots?.length) engine.restorePivots(saved.pivots);
  pivots?.invalidate();
  fitToContent();
  renderTabs();
  // The opened file only matters alongside the sheets saved from it.
  if (saved) void restoreSource();
  else void forgetSource();
}

// ---- Sheets --------------------------------------------------------------

const tabsEl = $('tabs');
const menuEl = $('tabmenu');

function saveView() {
  views.set(active, { cur, anchor, top: scroller.scrollTop, left: scroller.scrollLeft });
}

function switchSheet(id: number) {
  if (id === active) return;
  if (edit) commitEdit();
  showSheet(id);
}

/** Put another sheet on screen, leaving any edit alone. */
function showSheet(id: number) {
  saveView();
  active = id;
  charts.select(null);
  chartsDirty = true;
  const v = views.get(id) ?? { cur: { r: 0, c: 0 }, anchor: { r: 0, c: 0 }, top: 0, left: 0 };
  cur = v.cur;
  anchor = v.anchor;
  fitToContent();
  scroller.scrollTo(v.left, v.top);
  renderTabs();
  afterMove(false);
  save();
}

function stepSheet(by: number) {
  const i = sheetList.findIndex(([id]) => id === active);
  const next = sheetList[clamp(i + by, 0, sheetList.length - 1)];
  if (next) switchSheet(next[0]);
}

function renderTabs() {
  tabsEl.innerHTML = '';
  for (const [id, name] of sheetList) {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = `tab${id === active ? ' on' : ''}`;
    b.textContent = name;
    b.dataset.id = String(id);
    tabsEl.append(b);
  }
  const add = document.createElement('button');
  add.type = 'button';
  add.className = 'tab add';
  add.title = 'Add sheet';
  add.setAttribute('aria-label', 'Add sheet');
  add.textContent = '+';
  tabsEl.append(add);
}

/** Sheet operations change formula text, so earlier undo steps no longer apply. */
function forgetHistory() {
  undos.length = 0;
  redos.length = 0;
}

function addSheet() {
  const next = engine.nextSheet();
  if (!commit([op({ op: 'add_sheet', id: next.id, name: next.name })])) return;
  switchSheet(next.id);
}

function renameSheet(id: number, name: string) {
  const from = sheetList.find(([sid]) => sid === id)?.[1] ?? '';
  if (from === name.trim()) return;
  if (!commit([op({ op: 'rename_sheet', id, from, name: name.trim() })])) return;
  forgetHistory();
  renderTabs();
  syncBar();
  render();
  save();
}

function deleteSheet(id: number) {
  const name = sheetList.find(([sid]) => sid === id)?.[1] ?? '';
  const i = sheetList.findIndex(([sid]) => sid === id);
  if (!commit([op({ op: 'delete_sheet', id, name })])) return;
  forgetHistory();
  if (id === active) showSheetAfterDelete(i);
  renderTabs();
  afterMove(false);
  save();
}

/** The active sheet was deleted: show the one that took its place in the tabs (`i`, or the first). */
function showSheetAfterDelete(i: number) {
  active = -1; // so switchSheet doesn't save the deleted sheet's view
  const next = sheetList[clamp(i, 0, sheetList.length - 1)][0];
  const v = views.get(next) ?? { cur: { r: 0, c: 0 }, anchor: { r: 0, c: 0 }, top: 0, left: 0 };
  active = next;
  cur = v.cur;
  anchor = v.anchor;
  fitToContent();
  scroller.scrollTo(v.left, v.top);
}

/** Operations that turn a sheet's merges into `target`: unmerge what goes, merge what's new. */
function mergeOps(s: number, target: Merge[]): Op[] {
  const same = (a: Merge, b: Merge) => a.every((v, i) => v === b[i]);
  const now = mergesOf(s);
  const gone = now.filter((m) => !target.some((t) => same(t, m)));
  const fresh = target.filter((t) => !now.some((m) => same(t, m)));
  return [...(gone.length ? [op({ op: 'unmerge', sheet: s, areas: gone })] : []), ...fresh.map((area) => op({ op: 'merge', sheet: s, area }))];
}

function moveSheet(id: number, by: number) {
  const i = sheetList.findIndex(([sid]) => sid === id);
  const to = clamp(i + by, 0, sheetList.length - 1);
  if (to === i) return;
  if (!commit([op({ op: 'move_sheet', id, to })])) return;
  renderTabs();
  save();
}

/** Rename in place: the tab becomes a text field until Enter, Escape or blur. */
function startRename(id: number) {
  const tab = tabsEl.querySelector<HTMLButtonElement>(`.tab[data-id="${id}"]`);
  if (!tab) return;
  const field = document.createElement('input');
  field.className = 'tab-edit';
  field.value = tab.textContent ?? '';
  field.setAttribute('aria-label', 'Sheet name');
  field.spellcheck = false;
  tab.replaceWith(field);
  field.focus();
  field.select();
  let done = false;
  const finish = (commit: boolean) => {
    if (done) return;
    done = true;
    if (commit && field.value.trim() && field.value !== tab.textContent) renameSheet(id, field.value);
    else renderTabs();
    focusGrid();
  };
  field.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Enter') finish(true);
    else if (e.key === 'Escape') finish(false);
  });
  field.addEventListener('blur', () => finish(true));
}

let menuFor: number | null = null;
function openMenu(id: number, x: number, y: number) {
  menuFor = id;
  const del = menuEl.querySelector<HTMLButtonElement>('[data-act="delete"]')!;
  del.textContent = 'Delete';
  del.disabled = sheetList.length <= 1;
  menuEl.hidden = false;
  const box = menuEl.getBoundingClientRect();
  menuEl.style.left = `${Math.min(x, innerWidth - box.width - 8)}px`;
  menuEl.style.top = `${Math.max(8, y - box.height - 4)}px`;
}
function closeMenu() {
  menuEl.hidden = true;
  menuFor = null;
}

tabsEl.addEventListener('click', (e) => {
  const tab = (e.target as HTMLElement).closest<HTMLButtonElement>('.tab');
  if (!tab) return;
  if (tab.classList.contains('add')) return addSheet();
  if (isFormulaEdit()) return pointSheet(Number(tab.dataset.id));
  switchSheet(Number(tab.dataset.id));
  focusGrid();
});
// Typing a formula, a tab press mustn't take focus from the edit (whose blur would commit it).
tabsEl.addEventListener('pointerdown', (e) => {
  if (isFormulaEdit()) e.preventDefault();
});
tabsEl.addEventListener('dblclick', (e) => {
  const tab = (e.target as HTMLElement).closest<HTMLButtonElement>('.tab:not(.add)');
  if (tab) startRename(Number(tab.dataset.id));
});
tabsEl.addEventListener('contextmenu', (e) => {
  const tab = (e.target as HTMLElement).closest<HTMLButtonElement>('.tab:not(.add)');
  if (!tab) return;
  e.preventDefault();
  openMenu(Number(tab.dataset.id), e.clientX, e.clientY);
});
// Touch: hold a tab for the menu.
let holdTimer = 0;
tabsEl.addEventListener('pointerdown', (e) => {
  const tab = (e.target as HTMLElement).closest<HTMLButtonElement>('.tab:not(.add)');
  if (!tab || e.pointerType !== 'touch') return;
  holdTimer = window.setTimeout(() => openMenu(Number(tab.dataset.id), e.clientX, e.clientY), 500);
});
for (const ev of ['pointerup', 'pointercancel', 'pointerleave']) tabsEl.addEventListener(ev, () => clearTimeout(holdTimer));

menuEl.addEventListener('click', (e) => {
  const act = (e.target as HTMLElement).closest<HTMLButtonElement>('[data-act]')?.dataset.act;
  const id = menuFor;
  if (!act || id === null) return;
  if (act === 'delete') {
    // Deleting can't be undone (as in Excel), so it takes a second press.
    const b = e.target as HTMLButtonElement;
    if (b.textContent !== 'Delete for good?') {
      b.textContent = 'Delete for good?';
      return;
    }
    closeMenu();
    return deleteSheet(id);
  }
  closeMenu();
  if (act === 'rename') startRename(id);
  else if (act === 'left') moveSheet(id, -1);
  else if (act === 'right') moveSheet(id, 1);
});
document.addEventListener('pointerdown', (e) => {
  if (!menuEl.hidden && !menuEl.contains(e.target as Node)) closeMenu();
});

let fileName: string | null = null;

/** The workbook's name, centred in the title row as in Excel's window, and in the browser tab. */
function showDocName(name: string | null) {
  $('docname').textContent = name ?? '';
  document.title = name ? `${name} · xlsx-base` : 'xlsx-base';
}

async function restoreSource() {
  const src = await loadSource();
  if (!src) return;
  absorb(engine.setSource(src.bytes));
  useDefaultFont();
  render();
  fileName = src.name;
  showDocName(src.name);
}

// ---- Number formats ------------------------------------------------------

const picker_fmt = $<HTMLSelectElement>('fmt');
const customOption = document.createElement('option');

/** Show the active cell's format; a code not in the list appears as its own option. */
function syncFormatPicker() {
  const h = homeCell();
  const code = fmts.get(key(h.r, h.c)) ?? '';
  const known = [...picker_fmt.options].some((o) => o !== customOption && o.value === code);
  if (known) customOption.remove();
  else {
    customOption.value = code;
    customOption.textContent = code;
    picker_fmt.append(customOption);
  }
  picker_fmt.value = code;
}

/** Most cells one format change may touch, so a stray click can't stall the page. */
const MAX_FORMAT_CELLS = 500_000;

picker_fmt.addEventListener('change', () => {
  if (edit) commitEdit();
  const s = sel();
  const r1 = Math.min(s.r1, ROWS - 1);
  const c1 = Math.min(s.c1, COLS - 1);
  if ((r1 - s.r0 + 1) * (c1 - s.c0 + 1) > MAX_FORMAT_CELLS) {
    status('Select fewer cells to format', true);
    syncFormatPicker();
    return;
  }
  const targets: Target[] = [];
  for (let r = s.r0; r <= r1; r++) for (let c = s.c0; c <= c1; c++) targets.push({ r, c, fmt: picker_fmt.value });
  change(targets);
  focusGrid();
});

// ---- Cell styles -----------------------------------------------------------

const toolsEl = $('tools');
const fsizeEl = $<HTMLSelectElement>('fsize');
const fcolorEl = $<HTMLInputElement>('fcolor');
const fillEl = $<HTMLInputElement>('fill');
const bordersEl = $<HTMLSelectElement>('borders');

const activeLook = () => lookOf(styles.get(key(cur.r, cur.c)));

/** Restyle every selected cell: `edit` gets a copy of each cell's look and the selection. */
function restyle(edit_: (l: Look, r: number, c: number, s: Rect) => Look) {
  if (edit) commitEdit();
  const s = sel();
  const r1 = Math.min(s.r1, ROWS - 1);
  const c1 = Math.min(s.c1, COLS - 1);
  if ((r1 - s.r0 + 1) * (c1 - s.c0 + 1) > MAX_FORMAT_CELLS) return status('Select fewer cells to format', true);
  const rect = { r0: s.r0, c0: s.c0, r1, c1 };
  const targets: Target[] = [];
  for (let r = s.r0; r <= r1; r++) {
    for (let c = s.c0; c <= c1; c++) targets.push({ r, c, style: lookJson(edit_({ ...lookOf(styles.get(key(r, c))) }, r, c, rect)) });
  }
  change(targets);
  focusGrid();
}

/** Bold, italic, underline or strikethrough: on for all if the active cell lacks it, else off, as in Excel. */
function toggleFlag(f: 'b' | 'i' | 'u' | 's') {
  const on = !activeLook()[f];
  restyle((l) => ({ ...l, [f]: on ? 1 : undefined }));
}

function syncTools() {
  const l = activeLook();
  for (const b of toolsEl.querySelectorAll<HTMLButtonElement>('[data-flag]')) b.setAttribute('aria-pressed', String(!!l[b.dataset.flag as keyof Look]));
  for (const b of toolsEl.querySelectorAll<HTMLButtonElement>('[data-h]')) b.setAttribute('aria-pressed', String(l.h === b.dataset.h));
  $('wrap').setAttribute('aria-pressed', String(!!l.wrap));
  fsizeEl.value = l.sz && l.sz !== BASE_PT ? String(l.sz) : '';
  $('fcolor-sw').style.background = l.color ?? 'var(--fg)';
  $('fill-sw').style.background = l.fill ?? 'transparent';
  fcolorEl.value = (l.color ?? '#000000').toLowerCase();
  fillEl.value = (l.fill ?? '#ffff00').toLowerCase();
}

toolsEl.addEventListener('click', (e) => {
  const b = (e.target as HTMLElement).closest<HTMLButtonElement>('button');
  if (!b) return;
  if (b.dataset.flag) toggleFlag(b.dataset.flag as 'b' | 'i' | 'u' | 's');
  else if (b.dataset.h) {
    const h = activeLook().h === b.dataset.h ? undefined : b.dataset.h;
    restyle((l) => ({ ...l, h }));
  } else if (b.id === 'wrap') {
    const on = !activeLook().wrap;
    restyle((l) => ({ ...l, wrap: on ? 1 : undefined }));
  } else if (b.id === 'nofill') restyle((l) => ({ ...l, fill: undefined, color: undefined }));
  else if (b.id === 'cfbtn') {
    const r = b.getBoundingClientRect();
    cf.openMenu(r.left, r.bottom + 4);
  }
});
// Keep focus on the grid when using the toolbar with a mouse, as Excel's ribbon does.
toolsEl.addEventListener('pointerdown', (e) => {
  if ((e.target as HTMLElement).closest('button')) e.preventDefault();
});
fsizeEl.addEventListener('change', () => {
  const sz = fsizeEl.value ? Number(fsizeEl.value) : undefined;
  restyle((l) => ({ ...l, sz }));
  // Rows grow to fit bigger text unless their height was set by hand, as in Excel
  // (about 1.31 × the font size in points: 11pt text, 15pt rows).
  if (!sz || sz <= BASE_PT) return;
  const need = Math.round(sz * 1.3125 * 4) / 4;
  const s = sel();
  const grow: [number, LineVal][] = [];
  for (let r = s.r0; r <= Math.min(s.r1, ROWS - 1) && grow.length < 10_000; r++) {
    const v = lineVal(active, 'rows', r);
    if (v.size === null && !v.hidden && need > (axisPx(active, 'rows')?.def ?? 20) * 0.75) grow.push([r, { size: need, hidden: false }]);
  }
  changeLines('rows', grow);
});
fcolorEl.addEventListener('change', () => restyle((l) => ({ ...l, color: fcolorEl.value.toUpperCase() })));
fillEl.addEventListener('change', () => restyle((l) => ({ ...l, fill: fillEl.value.toUpperCase() })));
bordersEl.addEventListener('change', () => {
  const kind = bordersEl.value;
  bordersEl.value = '';
  if (!kind) return;
  restyle((l, r, c, s) => {
    const edge = kind === 'thick' ? 'thick' : 'thin';
    const outside = kind === 'outside' || kind === 'thick';
    if (kind === 'none') return { ...l, bl: undefined, br: undefined, bt: undefined, bb: undefined };
    if (kind === 'all') return { ...l, bl: 'thin', br: 'thin', bt: 'thin', bb: 'thin' };
    if (kind === 'double') return r === s.r1 ? { ...l, bb: 'double' } : l;
    const out = { ...l };
    if ((outside || kind === 'left') && c === s.c0) out.bl = edge;
    if ((outside || kind === 'right') && c === s.c1) out.br = edge;
    if ((outside || kind === 'top') && r === s.r0) out.bt = edge;
    if ((outside || kind === 'bottom') && r === s.r1) out.bb = edge;
    return out;
  });
});

// ---- Format Cells (⌘1) --------------------------------------------------------

const formatCells = new FormatCellsDialog({
  look: () => activeLook(),
  format: () => fmts.get(key(homeCell().r, homeCell().c)) ?? '',
  sample: (code) => engine.call('format_sample', [active, homeCell().r, homeCell().c], code).out,
  merged: () => {
    const s = sel();
    return within(mergesOf(active), s).some(([r0, c0, r1, c1]) => r0 === s.r0 && c0 === s.c0 && r1 === s.r1 && c1 === s.c1);
  },
  multi: () => {
    const s = sel();
    return s.r0 !== s.r1 || s.c0 !== s.c1;
  },
  apply: (edit_, code) => {
    // One step for undo: each selected cell's new look and number format together.
    const s = sel();
    const r1 = Math.min(s.r1, ROWS - 1);
    const c1 = Math.min(s.c1, COLS - 1);
    if ((r1 - s.r0 + 1) * (c1 - s.c0 + 1) > MAX_FORMAT_CELLS) return status('Select fewer cells to format', true);
    const rect = { r0: s.r0, c0: s.c0, r1, c1 };
    const targets: Target[] = [];
    for (let r = s.r0; r <= r1; r++) {
      for (let c = s.c0; c <= c1; c++) {
        const t: Target = { r, c };
        if (edit_) t.style = lookJson(edit_({ ...lookOf(styles.get(key(r, c))) }, r, c, rect));
        if (code !== null) t.fmt = code === 'General' ? '' : code;
        targets.push(t);
      }
    }
    change(targets);
    syncFormatPicker();
  },
  merge: (on) => (on ? mergeSelection() : unmergeSelection()),
  focus: () => focusGrid(),
});
$('fmtcells-btn').addEventListener('click', () => {
  if (edit) commitEdit();
  formatCells.open();
});

// ---- Opening .xlsx files -------------------------------------------------

const statusEl = $('status');
let statusTimer = 0;
function status(text: string, isError = false) {
  statusEl.textContent = text;
  statusEl.classList.toggle('error', isError);
  clearTimeout(statusTimer);
  statusTimer = window.setTimeout(() => (statusEl.textContent = ''), isError ? 8000 : 4000);
}

async function openFile(file: File) {
  try {
    openBytes(new Uint8Array(await file.arrayBuffer()), file.name);
  } catch (e) {
    status(e instanceof Error ? e.message : String(e), true);
  }
}

/** Load a workbook from its bytes; throws (keeping the current one) if they aren't one. */
function openBytes(bytes: Uint8Array, name: string) {
  if (edit) commitEdit();
  const result = engine.importXlsx(bytes);
  if (!result.ok) throw new Error(result.error);
  useDefaultFont();
  cf.invalidate();
  pivots?.invalidate();
  fileName = name;
  if (!isEmbedded) void saveSource({ name, bytes });
  // The engine now holds the file's workbook; mirror it.
  inputs.clear();
  fmts.clear();
  shown.clear();
  views.clear();
  for (const [s, r, c, input] of result.cells) inputs.set(kk(s, r, c), input);
  for (const [s, r, c, fmt] of result.formats) fmts.set(kk(s, r, c), fmt);
  styles.clear();
  for (const [s, r, c, style] of result.styles) styles.set(kk(s, r, c), style);
  absorb(result.changes);
  sheetList = result.sheets;
  active = sheetList[0][0];
  linePx.clear();
  sheetViews.clear();
  for (const [id] of sheetList) readLines(id);
  forgetHistory();
  charts.select(null);
  chartsDirty = true;
  fitToContent();
  anchor = cur = { r: 0, c: 0 };
  scroller.scrollTo(0, 0);
  renderTabs();
  afterMove(false);
  save();
  showDocName(name);
  const n = sheetList.length;
  status(`${n} sheet${n === 1 ? '' : 's'}, ${result.cells.length.toLocaleString()} cells`);
}

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

$('save').addEventListener('click', () => {
  if (edit) commitEdit();
  if (embed) return embed.saveRequest();
  const result = engine.exportXlsx();
  if (!result.ok) return status(result.error, true);
  const name = fileName ?? 'Book1.xlsx';
  const url = URL.createObjectURL(new Blob([result.bytes as BlobPart], { type: XLSX_TYPE }));
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
  status(`Saved ${name}`);
  focusGrid();
});

const picker = $<HTMLInputElement>('picker');
$('open').addEventListener('click', () => picker.click());
picker.addEventListener('change', () => {
  const file = picker.files?.[0];
  picker.value = '';
  if (file) void openFile(file);
});
window.addEventListener('dragover', (e) => {
  if (e.dataTransfer?.types.includes('Files')) e.preventDefault();
});
window.addEventListener('drop', (e) => {
  const file = e.dataTransfer?.files[0];
  // Embedded, the host decides what's open.
  if (!file || isEmbedded) return;
  e.preventDefault();
  void openFile(file);
});

// Data validation: dropdowns, input messages, alerts and the dialog (validation.ts).
const validation = new Validation({
  engine,
  layer: sizer,
  sheet: () => active,
  cell: homeCell,
  selection: sel,
  box: curBox,
  area: (r0, c0, r1, c1) => ({ x: colX(c0), y: rowY(r0), w: colX(c1 + 1) - colX(c0), h: rowY(r1 + 1) - rowY(r0) }),
  enter: (s, r, c, text) => {
    change([{ s, r, c, input: text }], { infer: true });
    afterMove(false);
  },
  commit,
  rulesChanged: (s, before, after) => {
    undos.push({ s, rules: [before, after] });
    redos.length = 0;
    afterMove(false);
    save();
  },
  status,
  focus: focusGrid,
  redraw: render,
});

pivots = new Pivots({
  engine,
  commit,
  active: () => active,
  selection: sel,
  cursor: () => homeCell(),
  sheets: () => sheetList,
  addSheet() {
    const next = engine.nextSheet();
    if (!commit([op({ op: 'add_sheet', id: next.id, name: next.name })])) return null;
    renderTabs();
    return next.id;
  },
  showSheet: switchSheet,
  select(r, c) {
    cur = anchor = { r, c };
    afterMove();
  },
  status,
  record(step) {
    undos.push(step);
    redos.length = 0;
  },
  cellBox: (r, c) => ({ x: colX(c), y: rowY(r), w: colW(c), h: rowH(r) }),
  sizer,
  changed() {
    renderTabs();
    syncBar();
    render();
    save();
  },
});
// ---- Editing together -----------------------------------------------------
//
// Sharing belongs to the host that embeds the grid (docs/embedding.md, "Sync
// tunnel"): when it says the open document is shared, every local edit goes
// to the document's session through `onLocalOps`, everyone else's come back
// through `applyRemote`, and others' selected cells show as outlines. The
// session itself is the host's.

let sync: Sync | null = null;
let peers: Peer[] = [];
const shareEl = document.createElement('span');
shareEl.id = 'sharestate';
shareEl.title = 'Others see your account name.';
$('top').append(shareEl);
onLocalOps((ops) => void sync?.sent(ops));

/**
 * Embedded in a host that says this document is shared: sync through the
 * host's tunnel (embed.ts). The host supplied the file (the shared
 * baseline) and keeps the document, so nothing is stored or fetched here;
 * others' edits mark it dirty so the host's copy keeps up.
 */
async function startEmbeddedSync() {
  if (sync || !embed) return;
  const doc = embed.current();
  const s = await Sync.open({
    engine,
    apply: (ops) => {
      const ok = applyRemote(ops);
      if (ok) embed?.dirty(true);
      return ok;
    },
    connect: embed.tunnel(),
    name: myName(),
  });
  // Unshared, or another document opened, while connecting.
  if (!embed || embed.current() !== doc || sync) return s.close();
  sync = s;
  document.body.classList.add('shared');
  watchSync(s);
  showShareState();
}

/** Stop syncing (the host unshared or closed the document). */
function stopSync() {
  sync?.close();
  sync = null;
  peers = [];
  drawPeers();
  document.body.classList.remove('shared');
  showShareState();
}

/** What a shared copy does as sync tells it things. */
function watchSync(s: Sync) {
  s.on('reset', () => {
    // The session's copy replaced this one.
    forgetHistory();
    if (!sheetList.some(([sid]) => sid === active)) showSheetAfterDelete(0);
    fitToContent();
    renderTabs();
    afterMove(false);
  });
  s.on('presence', (p) => {
    peers = p;
    drawPeers();
    showShareState();
  });
  s.on('status', (st) => {
    syncState = st.state;
    showShareState();
  });
  s.on('gone', (reason) => status(`${reason}. Your copy stays here.`, true));
  s.on('rejected', (reason) => status(`Your latest edits couldn't be applied (${reason}); showing the shared copy`, true));
}

/** The host's signed-in name for this person, shown to others ("Guest" if it gave none). */
let hostName: string | null = null;
const myName = () => hostName ?? 'Guest';

function syncFailed(e: unknown) {
  console.error('sync:', e);
  status(`Couldn't open the shared workbook: ${e instanceof Error ? e.message : String(e)}`, true);
}

let syncState = 'connecting';
function showShareState() {
  if (!sync) return (shareEl.textContent = '');
  if (syncState !== 'online') {
    shareEl.textContent = syncState === 'offline' ? 'Shared · offline, edits will send when back' : 'Shared · connecting…';
    return;
  }
  const others = peers.length ? ` · ${peers.length} other${peers.length === 1 ? '' : 's'} here` : '';
  shareEl.textContent = `Shared as ${myName()}${others}`;
}

/** Everyone else's selected cell on this sheet, as a coloured outline with their name. */
function drawPeers() {
  for (const el of document.querySelectorAll('.peer')) el.remove();
  peers.forEach((p, i) => {
    if (!p.sel || p.sel.sheet !== active) return;
    const el = document.createElement('div');
    el.className = 'peer';
    el.style.setProperty('--peer', `hsl(${(i * 137 + 20) % 360} 70% 50%)`);
    el.dataset.name = p.name || 'Guest';
    const m = cellRect(mergesOf(active), { r: p.sel.row, c: p.sel.col });
    place(el, m.r0, m.c0, m.r1 - m.r0 + 1, m.c1 - m.c0 + 1);
    cursorEl.before(el);
  });
}

if (isEmbedded) startEmbedded();
else load();
afterMove(false);
focusGrid();

function startEmbedded() {
  document.body.classList.add('embedded');
  $('save').title = 'Save';
  $('save').setAttribute('aria-label', 'Save');
  // The engine is still empty: its export is the blank workbook a new document starts from.
  const blank = engine.exportXlsx();
  if (!blank.ok) throw new Error(blank.error);
  const blankBytes = blank.bytes;
  const fresh = (name = 'Book1.xlsx') => openBytes(blankBytes, name);
  fresh();
  onLocalOps(() => embed?.dirty(true));
  window.addEventListener('keydown', (e) => {
    if ((e.metaKey || e.ctrlKey) && !e.altKey && e.key.toLowerCase() === 's') {
      e.preventDefault();
      if (edit) commitEdit();
      embed?.saveRequest();
    }
    // Capture: the grid's own key handling stops some keys before they bubble.
  }, true);
  embed = startEmbed(window as unknown as Parameters<typeof startEmbed>[0], __EMBED_ORIGINS__, {
    open(bytes, name) {
      stopSync();
      if (bytes) openBytes(bytes, name || 'Book1.xlsx');
      else fresh(name || 'Book1.xlsx');
      forgetHistory();
    },
    save() {
      if (edit) commitEdit();
      const r = engine.exportXlsx();
      if (!r.ok) throw new Error(r.error);
      return r.bytes;
    },
    saved() {
      status(`Saved ${fileName ?? 'Book1.xlsx'}`);
    },
    close() {
      stopSync();
      fresh();
    },
    share(shared, name) {
      if (!shared) {
        hostName = null;
        return stopSync();
      }
      const renamed = (name ?? null) !== hostName;
      hostName = name ?? null;
      if (!sync) return void startEmbeddedSync().catch(syncFailed);
      if (renamed) sync.rename(myName());
      showShareState();
    },
  }, { name: 'xlsx-base', version: '0.1.0', formats: ['xlsx'] });
}
