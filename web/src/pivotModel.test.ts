import { describe, expect, it } from 'vitest';
import { defaultName, displayOrder, filterText, moveEntry, placeField, setSummary, showItems, tickField, untickField, zonesOf, type PivotModel } from './pivotModel';

const model = (): PivotModel => ({
  name: 'PivotTable1',
  sheet: 1,
  at: [2, 0],
  source: { sheet: 0, area: [0, 0, 5, 2], name: null },
  fields: [
    { name: 'Region', sort: 'manual', items: ['East', 'West', null], hidden: [] },
    { name: 'Product', sort: 'manual', items: ['Pears', 'Apples'], hidden: [] },
    { name: 'Sales', sort: 'manual', items: [10, 20, null], hidden: [] },
  ],
  rows: [],
  cols: [],
  pages: [],
  values: [],
  grand_row: true,
  grand_col: true,
  subtotals: true,
  layout: 'compact',
  file: null,
  editable: true,
  table: [2, 0, 2, 0],
  filters: null,
});

describe('field list edits', () => {
  it('ticks numbers into Values and anything else into Rows, as Excel does', () => {
    let p = tickField(model(), 0);
    p = tickField(p, 2);
    expect(p.rows).toEqual([0]);
    expect(p.values).toEqual([{ field: 2, summary: 'sum', name: 'Sum of Sales', format: null }]);
    expect(zonesOf(p, 2)).toEqual(['values']);
    expect(untickField(p, 2).values).toEqual([]);
  });

  it('keeps a field in one of Filters, Columns and Rows', () => {
    let p = placeField(model(), 0, 'rows');
    p = placeField(p, 1, 'rows');
    p = placeField(p, 0, 'cols');
    expect([p.rows, p.cols]).toEqual([[1], [0]]);
    p = moveEntry(p, 'rows', 0, 'pages', 0);
    expect([p.rows, p.pages]).toEqual([[], [1]]);
  });

  it('reorders within an area', () => {
    let p = placeField(placeField(model(), 0, 'rows'), 1, 'rows');
    p = moveEntry(p, 'rows', 1, 'rows', 0);
    expect(p.rows).toEqual([1, 0]);
  });

  it('moves between Values and the other areas', () => {
    let p = placeField(model(), 2, 'values');
    p = placeField(p, 2, 'values');
    expect(p.values.map((v) => v.name)).toEqual(['Sum of Sales', 'Sum of Sales2']);
    p = moveEntry(p, 'values', 1, 'rows', 0);
    expect([p.rows, p.values.length]).toEqual([[2], 1]);
    p = moveEntry(p, 'rows', 0, 'values', 0);
    expect([p.rows, p.values.map((v) => v.field)]).toEqual([[], [2, 2]]);
  });

  it('renames a default caption with its summary, but not a custom one', () => {
    let p = placeField(model(), 2, 'values');
    p = setSummary(p, 0, 'countNums');
    expect(p.values[0].name).toBe('Count of Sales');
    p.values[0].name = 'Takings';
    expect(setSummary(p, 0, 'max').values[0].name).toBe('Takings');
    expect(defaultName(p, 2, 'max')).toBe('Max of Sales');
  });

  it('filters by the items shown', () => {
    const p = showItems(model(), 0, [1]);
    expect(p.fields[0].hidden).toEqual([0, 2]);
    expect(filterText(p.fields[0], ['East', 'West', '(blank)'])).toBe('West');
    expect(filterText(showItems(p, 0, [0, 1]).fields[0], [])).toBe('(Multiple Items)');
    expect(filterText(showItems(p, 0, [0, 1, 2]).fields[0], [])).toBe('(All)');
  });

  it('orders items as the engine does: blanks last either way', () => {
    const f = { name: 'x', sort: 'ascending' as const, items: ['b', null, 3, 'A', 1], hidden: [] };
    const labels = ['b', '(blank)', '3', 'A', '1'];
    expect(displayOrder(f, labels)).toEqual([4, 2, 3, 0, 1]);
    expect(displayOrder({ ...f, sort: 'descending' }, labels)).toEqual([0, 3, 2, 4, 1]);
    expect(displayOrder({ ...f, sort: 'manual' }, labels)).toEqual([0, 1, 2, 3, 4]);
  });
});
