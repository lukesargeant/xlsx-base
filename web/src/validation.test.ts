import { describe, expect, it } from 'vitest';
import { parseSqref, sqrefText, subtract, withRuleOn, type Area, type Rule } from './validation';

const rule = (sqref: string, extra: Partial<Rule> = {}): Rule => ({
  sqref,
  type: 'list',
  operator: 'between',
  formula1: '"a,b"',
  formula2: '',
  errorStyle: 'stop',
  allowBlank: true,
  dropdown: true,
  showInputMessage: false,
  showErrorMessage: true,
  errorTitle: '',
  error: '',
  promptTitle: '',
  prompt: '',
  ...extra,
});

describe('sqref', () => {
  it('reads and writes cells and areas', () => {
    expect(parseSqref('A1:B3 D5 $C$2:c1')).toEqual([
      [0, 0, 2, 1],
      [4, 3, 4, 3],
      [0, 2, 1, 2],
    ]);
    expect(sqrefText([[0, 0, 2, 1], [4, 3, 4, 3], [0, 26, 9, 27]])).toBe('A1:B3 D5 AA1:AB10');
    expect(parseSqref('A1 nowhere')).toBeNull();
    expect(parseSqref('A0')).toBeNull();
  });
});

describe('subtract', () => {
  it('leaves an area alone when the cut misses it', () => {
    expect(subtract([0, 0, 4, 4], [6, 0, 7, 4])).toEqual([[0, 0, 4, 4]]);
  });
  it('cuts a hole into four bands', () => {
    const left = subtract([0, 0, 4, 4], [2, 2, 2, 2]);
    expect(left).toEqual([
      [0, 0, 1, 4],
      [3, 0, 4, 4],
      [2, 0, 2, 1],
      [2, 3, 2, 4],
    ]);
    const cells = (as: Area[]) => as.reduce((n, [a, b, c, d]) => n + (c - a + 1) * (d - b + 1), 0);
    expect(cells(left)).toBe(24);
  });
  it('removes an area the cut covers', () => {
    expect(subtract([1, 1, 2, 2], [0, 0, 5, 5])).toEqual([]);
  });
});

describe('withRuleOn', () => {
  it('replaces a rule covering exactly the area, keeping what the dialog does not show', () => {
    const rules = [rule('B2:B9', { ext: true, extra: ' imeMode="off"' }), rule('D1')];
    const out = withRuleOn(rules, [1, 1, 8, 1], rule('', { type: 'whole', formula1: '1', formula2: '9' }));
    expect(out.map((r) => [r.sqref, r.type, r.ext, r.extra])).toEqual([
      ['B2:B9', 'whole', true, ' imeMode="off"'],
      ['D1', 'list', undefined, undefined],
    ]);
  });
  it('takes the area out of other rules and adds the new one', () => {
    const out = withRuleOn([rule('A1:A10')], [4, 0, 5, 0], rule('', { type: 'decimal' }));
    expect(out.map((r) => [r.sqref, r.type])).toEqual([
      ['A1:A4 A7:A10', 'list'],
      ['A5:A6', 'decimal'],
    ]);
  });
  it('clears, dropping rules left with no cells', () => {
    expect(withRuleOn([rule('A1:A10'), rule('C3')], [0, 0, 20, 5], null)).toEqual([]);
  });
});
