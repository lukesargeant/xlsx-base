import { describe, expect, it } from 'vitest';
import { absRef, anchorBox, boxAnchor, chartSvg, currentRegion, guessSeries, kindId, niceTicks, opsBetween, quoteSheet, type CellKind, type ChartObject, type Geo } from './charts';

/** A grid of cells from rows of text: numbers are 'n', other text 't', '' empty. */
function grid(rows: string[][]) {
  return (r: number, c: number): CellKind => {
    const v = rows[r]?.[c] ?? '';
    return v === '' ? '' : isNaN(Number(v)) ? 't' : 'n';
  };
}
const fs = (s: { name: unknown; cat: unknown; val: unknown }[]) =>
  s.map((x) => [x.name, x.cat, x.val].map((d) => (d as { f: string } | null)?.f ?? null));

describe('guessing series from a selection', () => {
  const table = [
    ['', 'Apples', 'Pears'],
    ['North', '3', '4'],
    ['South', '5', '6'],
    ['West', '1', '2'],
  ];
  it('takes a header row and a label column, series down the columns', () => {
    expect(fs(guessSeries({ r0: 0, c0: 0, r1: 3, c1: 2 }, grid(table), 'Sheet1'))).toEqual([
      ['Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4'],
      ['Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4'],
    ]);
  });
  it('treats a text corner over labels as their heading', () => {
    const t = table.map((r) => [...r]);
    t[0][0] = 'Region';
    expect(fs(guessSeries({ r0: 0, c0: 0, r1: 3, c1: 2 }, grid(t), 'Sheet1'))[0]).toEqual(['Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4']);
  });
  it('runs series across rows when there are more columns than rows', () => {
    const wide = [
      ['', 'Jan', 'Feb', 'Mar', 'Apr'],
      ['Sales', '1', '2', '3', '4'],
    ];
    expect(fs(guessSeries({ r0: 0, c0: 0, r1: 1, c1: 4 }, grid(wide), 'Q1 Sales'))).toEqual([["'Q1 Sales'!$A$2", "'Q1 Sales'!$B$1:$E$1", "'Q1 Sales'!$B$2:$E$2"]]);
  });
  it('charts bare numbers with no names or categories', () => {
    const nums = [['1', '2'], ['3', '4'], ['5', '6']];
    expect(fs(guessSeries({ r0: 0, c0: 0, r1: 2, c1: 1 }, grid(nums), 'S'))).toEqual([
      [null, null, 'S!$A$1:$A$3'],
      [null, null, 'S!$B$1:$B$3'],
    ]);
  });
  it('uses the first column of numbers as x values for scatter charts', () => {
    const xy = [['x', 'y'], ['1', '2'], ['3', '5']];
    expect(fs(guessSeries({ r0: 0, c0: 0, r1: 2, c1: 1 }, grid(xy), 'S', 'scatter'))).toEqual([['S!$B$1', 'S!$A$2:$A$3', 'S!$B$2:$B$3']]);
  });
  it('finds the block of data around one cell', () => {
    const t = [...table, [], ['x']];
    const filled = (r: number, c: number) => grid(t)(r, c) !== '' || (r === 0 && c === 0);
    expect(currentRegion(2, 1, filled)).toEqual({ r0: 0, c0: 0, r1: 3, c1: 2 });
  });
});

describe('references', () => {
  it('quotes sheet names as formulas need', () => {
    expect([quoteSheet('Data'), quoteSheet('Q1 Sales'), quoteSheet("Bob's"), quoteSheet('A1'), quoteSheet('2024')]).toEqual(['Data', "'Q1 Sales'", "'Bob''s'", "'A1'", "'2024'"]);
    expect(absRef('Data', 1, 0, 4, 0)).toBe('Data!$A$2:$A$5');
    expect(absRef('Data', 0, 27)).toBe('Data!$AB$1');
  });
});

describe('anchors', () => {
  // Columns 64 px, rows 20 px.
  const g: Geo = { colX: (c) => c * 64, rowY: (r) => r * 20, colAt: (x) => Math.floor(x / 64), rowAt: (y) => Math.floor(y / 20) };
  it('place objects by their cells and offsets', () => {
    expect(anchorBox({ type: 'two', from: [1, 9525 * 10, 2, 0], to: [3, 0, 5, 9525 * 4] }, g)).toEqual({ x: 74, y: 40, w: 118, h: 64 });
    expect(anchorBox({ type: 'one', from: [1, 0, 1, 0], ext: [9525 * 100, 9525 * 50] }, g)).toEqual({ x: 64, y: 20, w: 100, h: 50 });
    expect(anchorBox({ type: 'abs', pos: [9525 * 5, 9525 * 6], ext: [9525, 9525] }, g)).toEqual({ x: 5, y: 6, w: 1, h: 1 });
  });
  it('round-trip through boxes, keeping their kind', () => {
    const two = { type: 'two' as const, from: [1, 95250, 2, 0] as [number, number, number, number], to: [3, 0, 5, 38100] as [number, number, number, number], edit: 'oneCell' as const };
    expect(boxAnchor(anchorBox(two, g), two, g)).toEqual(two);
    expect(boxAnchor({ x: 70, y: 25, w: 10, h: 10 }, { type: 'one', from: [0, 0, 0, 0], ext: [0, 0] }, g)).toEqual({ type: 'one', from: [1, 57150, 1, 47625], ext: [95250, 95250] });
  });
});

describe('drawing', () => {
  it('picks round axis steps', () => {
    expect(niceTicks(0, 170)).toEqual([0, 50, 100, 150, 200]);
    expect(niceTicks(-12, 37)).toEqual([-20, -10, 0, 10, 20, 30, 40]);
    expect(niceTicks(0, 0)).toEqual([0, 1]);
  });
  const view = { title: 'Sales', series: [{ name: 'A', cats: ['x', 'y'], xs: [null, null], vals: [1, 2] }, { name: 'B', cats: ['x', 'y'], xs: [null, null], vals: [3, null] }] };
  const base: ChartObject = { id: 'c', name: '', anchor: { type: 'abs', pos: [0, 0], ext: [0, 0] }, kind: 'column', grouping: 'clustered', legend: 'b', view };
  it('draws every kind', () => {
    const count = (svg: string, tag: string) => svg.split(`<${tag}`).length - 1;
    // Background plus three bars (a gap where B has no value).
    expect(count(chartSvg(base, 400, 300), 'rect')).toBe(1 + 2 + 3);
    expect(chartSvg(base, 400, 300)).toContain('>Sales</text>');
    expect(count(chartSvg({ ...base, kind: 'pie', legend: null }, 400, 300), 'path')).toBe(2);
    expect(count(chartSvg({ ...base, kind: 'doughnut' }, 400, 300), 'path')).toBe(2);
    expect(count(chartSvg({ ...base, kind: 'line', markers: true, legend: null }, 400, 300), 'circle')).toBe(3);
    expect(count(chartSvg({ ...base, kind: 'area', grouping: 'stacked' }, 400, 300), 'polygon')).toBe(2);
    expect(count(chartSvg({ ...base, kind: 'scatter' }, 400, 300), 'circle')).toBe(3);
    expect(chartSvg({ ...base, kind: 'bar', grouping: 'percent' }, 400, 300)).toContain('>100%</text>');
    expect(chartSvg({ id: 'p', name: 'Picture 8', opaque: 'Picture', anchor: base.anchor }, 200, 100)).toContain('Picture · Picture 8');
    expect(chartSvg({ ...base, view: { ...view, title: '<b>&' } }, 400, 300)).toContain('&lt;b&gt;&amp;');
  });
});

describe('undo', () => {
  const c: ChartObject = { id: 'c1', name: '', anchor: { type: 'two', from: [0, 0, 0, 0], to: [5, 0, 10, 0] }, kind: 'line', markers: true, grouping: 'clustered', title: 'T', series: [] };
  it('turns one state into another with operations', () => {
    expect(opsBetween(0, null, c)).toEqual([{ v: 1, op: 'add_chart', sheet: 0, chart: c }]);
    expect(opsBetween(0, c, null)).toEqual([{ v: 1, op: 'delete_chart', sheet: 0, id: 'c1' }]);
    const moved = { ...c, anchor: { ...c.anchor, from: [1, 0, 1, 0] } } as ChartObject;
    expect(opsBetween(0, moved, c).map((o) => o.op)).toEqual(['move_chart', 'set_chart']);
    expect(kindId(c)).toBe('line-markers');
    expect(kindId({ ...c, kind: 'bar', grouping: 'percent' })).toBe('bar-percent');
  });
});
