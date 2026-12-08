// Pivot table models as the engine writes them (engine/src/pivot.rs, `Pivot::to_json`),
// and the field-list edits on them: pure functions, so they're unit tested
// (pivotModel.test.ts) apart from the panel that calls them (pivot.ts).

/** A field item: blank is null, errors are {e: "#N/A"}. */
export type Item = null | number | string | boolean | { e: string };
export type Summary = 'sum' | 'count' | 'average' | 'max' | 'min' | 'countNums';
export type Sort = 'manual' | 'ascending' | 'descending';
export type Area = [number, number, number, number];
export type Field = { name: string; sort: Sort; items: Item[]; hidden: number[] };
export type ValueField = { field: number; summary: Summary; name: string; format: string | null };
export type PivotModel = {
  name: string;
  sheet: number;
  at: [number, number];
  source: { sheet: number; area: Area | null; name: string | null };
  fields: Field[];
  rows: number[];
  cols: number[];
  pages: number[];
  values: ValueField[];
  /** The Grand Total row at the bottom, and column on the right. */
  grand_row: boolean;
  grand_col: boolean;
  subtotals: boolean;
  layout: 'compact' | 'tabular';
  file: string | null;
  editable: boolean;
  table: Area;
  filters: Area | null;
};

/** The four areas of Excel's field list, top to bottom. */
export type Zone = 'pages' | 'cols' | 'rows' | 'values';
export const ZONES: [Zone, string][] = [
  ['pages', 'Filters'],
  ['cols', 'Columns'],
  ['rows', 'Rows'],
  ['values', 'Values'],
];

/** Summarize Values By, in Excel's order, with the word its default captions use. */
export const SUMMARIES: [Summary, string, string][] = [
  ['sum', 'Sum', 'Sum'],
  ['count', 'Count', 'Count'],
  ['average', 'Average', 'Average'],
  ['max', 'Max', 'Max'],
  ['min', 'Min', 'Min'],
  ['countNums', 'Count Numbers', 'Count'],
];

const word = (s: Summary) => SUMMARIES.find((x) => x[0] === s)![2];
const clone = (p: PivotModel): PivotModel => JSON.parse(JSON.stringify(p));
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();

/** Excel's default caption ("Sum of Sales"), numbered if taken ("Sum of Sales2"). */
export function defaultName(p: PivotModel, field: number, summary: Summary, except = -1): string {
  const base = `${word(summary)} of ${p.fields[field]?.name ?? ''}`;
  const taken = (n: string) => p.fields.some((f) => same(f.name, n)) || p.values.some((v, i) => i !== except && same(v.name, n));
  if (!taken(base)) return base;
  for (let n = 2; ; n++) if (!taken(`${base}${n}`)) return `${base}${n}`;
}

/** Whether a field holds only numbers (blanks aside), so ticking it sums it, as in Excel. */
export function isNumeric(f: Field): boolean {
  const filled = f.items.filter((i) => i !== null);
  return filled.length > 0 && filled.every((i) => typeof i === 'number');
}

/** The areas a field is in (a field may be in Values and one other area). */
export function zonesOf(p: PivotModel, field: number): Zone[] {
  const out: Zone[] = [];
  if (p.pages.includes(field)) out.push('pages');
  if (p.cols.includes(field)) out.push('cols');
  if (p.rows.includes(field)) out.push('rows');
  if (p.values.some((v) => v.field === field)) out.push('values');
  return out;
}

/** Ticking a field in the list: numbers go to Values, anything else to Rows (Excel's rule). */
export function tickField(p: PivotModel, field: number): PivotModel {
  return placeField(p, field, isNumeric(p.fields[field]) ? 'values' : 'rows');
}

/** Unticking: the field leaves every area. */
export function untickField(p: PivotModel, field: number): PivotModel {
  const q = clone(p);
  for (const z of ['pages', 'cols', 'rows'] as const) q[z] = q[z].filter((f) => f !== field);
  q.values = q.values.filter((v) => v.field !== field);
  return q;
}

/**
 * Put a field in an area at a position (end by default). A field is in at
 * most one of Filters, Columns and Rows, so moving it there takes it out of
 * the others. Values can hold a field more than once (Sum and Count of Sales).
 */
export function placeField(p: PivotModel, field: number, zone: Zone, at = Infinity): PivotModel {
  const q = clone(p);
  if (zone === 'values') {
    const v: ValueField = { field, summary: 'sum', name: '', format: null };
    q.values.splice(Math.min(at, q.values.length), 0, v);
    v.name = defaultName(q, field, 'sum', q.values.indexOf(v));
    return q;
  }
  for (const z of ['pages', 'cols', 'rows'] as const) q[z] = q[z].filter((f) => f !== field);
  q[zone].splice(Math.min(at, q[zone].length), 0, field);
  return q;
}

/**
 * Move the entry at `index` of area `from` to area `to` at `at`. A value
 * moved to another area brings its field (and leaves Values); a field moved
 * to Values adds it there as a Sum, as dragging does in Excel.
 */
export function moveEntry(p: PivotModel, from: Zone, index: number, to: Zone, at: number): PivotModel {
  if (from === 'values') {
    const v = p.values[index];
    if (!v) return p;
    if (to === 'values') {
      const q = clone(p);
      const [moved] = q.values.splice(index, 1);
      q.values.splice(Math.min(at, q.values.length), 0, moved);
      return q;
    }
    const q = clone(p);
    q.values.splice(index, 1);
    return placeField(q, v.field, to, at);
  }
  const field = p[from][index];
  if (field === undefined) return p;
  if (to === 'values') {
    const q = clone(p);
    q[from] = q[from].filter((f) => f !== field);
    return placeField(q, field, 'values', at);
  }
  if (to === from) {
    const q = clone(p);
    q[from].splice(index, 1);
    q[from].splice(Math.min(at, q[from].length), 0, field);
    return q;
  }
  return placeField(p, field, to, at);
}

/** Change how a value summarizes; a default caption follows ("Sum of" → "Count of"). */
export function setSummary(p: PivotModel, index: number, summary: Summary): PivotModel {
  const q = clone(p);
  const v = q.values[index];
  const wasDefault = v.name === defaultName(p, v.field, v.summary, index);
  v.summary = summary;
  if (wasDefault) v.name = defaultName(q, v.field, summary, index);
  return q;
}

/** Show only these items of a field (indexes into its items); all of them clears the filter. */
export function showItems(p: PivotModel, field: number, shown: number[]): PivotModel {
  const q = clone(p);
  const keep = new Set(shown);
  q.fields[field].hidden = q.fields[field].items.map((_, i) => i).filter((i) => !keep.has(i));
  return q;
}

/** What a filter cell says: (All), the one item shown, or (Multiple Items). */
export function filterText(f: Field, labels: string[]): string {
  if (!f.hidden.length) return '(All)';
  const shown = f.items.map((_, i) => i).filter((i) => !f.hidden.includes(i));
  return shown.length === 1 ? (labels[shown[0]] ?? '') : '(Multiple Items)';
}

/** Item indexes in the order a field shows them (as the engine's `Field::display_order`). */
export function displayOrder(f: Field, labels: string[]): number[] {
  const order = f.items.map((_, i) => i);
  if (f.sort === 'manual') return order;
  const rank = (i: Item) => (typeof i === 'number' ? 0 : typeof i === 'string' ? 1 : typeof i === 'boolean' ? 2 : i === null ? 4 : 3);
  const cmp = (a: number, b: number) => {
    const [x, y] = [f.items[a], f.items[b]];
    if (rank(x) !== rank(y)) return rank(x) - rank(y);
    if (typeof x === 'number' && typeof y === 'number') return x - y;
    return (labels[a] ?? '').toLowerCase().localeCompare((labels[b] ?? '').toLowerCase());
  };
  order.sort(cmp);
  if (f.sort === 'descending') {
    const blanks = order.filter((i) => f.items[i] === null);
    return [...order.filter((i) => f.items[i] !== null).reverse(), ...blanks];
  }
  return order;
}
