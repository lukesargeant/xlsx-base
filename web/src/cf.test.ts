import { describe, expect, it } from 'vitest';
import { clearIn, dataBarRule, describe as describeRule, highlightRule, iconRule, overlay, parseSqref, scaleRule, sqrefOf, subtract, todaySerial, valueFormula } from './cf';

describe('ranges', () => {
  it('reads and writes sqref lists', () => {
    const r = parseSqref('A1:B5 $D$3 c2:a1');
    expect(r).toEqual([
      { r0: 0, c0: 0, r1: 4, c1: 1 },
      { r0: 2, c0: 3, r1: 2, c1: 3 },
      { r0: 0, c0: 0, r1: 1, c1: 2 },
    ]);
    expect(sqrefOf(r)).toBe('A1:B5 D3 A1:C2');
    expect(parseSqref('nonsense')).toEqual([]);
  });

  it('takes a selection out of a range', () => {
    const a = { r0: 0, c0: 0, r1: 9, c1: 3 };
    expect(sqrefOf(subtract(a, { r0: 2, c0: 1, r1: 3, c1: 1 }))).toBe('A1:D2 A5:D10 A3:A4 C3:D4');
    expect(subtract(a, { r0: 0, c0: 0, r1: 20, c1: 20 })).toEqual([]);
    expect(subtract(a, { r0: 20, c0: 0, r1: 21, c1: 0 })).toEqual([a]);
  });

  it('clears rules from the selection, dropping rules left with nothing', () => {
    const rules = [
      { sqref: 'A1:A10', type: 'duplicateValues' },
      { sqref: 'B1:B2', type: 'duplicateValues' },
      { sqref: 'C1', type: 'duplicateValues' },
    ];
    expect(clearIn(rules, { r0: 0, c0: 0, r1: 4, c1: 1 }).map((r) => r.sqref)).toEqual(['A6:A10', 'C1']);
  });
});

describe('presets', () => {
  it('writes typed values as Excel stores them', () => {
    expect(valueFormula('5')).toBe('5');
    expect(valueFormula(' -1.5e3 ')).toBe('-1.5e3');
    expect(valueFormula('=$B$1*2')).toBe('$B$1*2');
    expect(valueFormula('$B$1')).toBe('$B$1');
    expect(valueFormula('say "hi"')).toBe('"say ""hi"""');
  });

  it('builds the highlight rules', () => {
    const fmt = { fill: '#FFC7CE' };
    expect(highlightRule('between', 'A1:A5', ['1', '9'], fmt)).toEqual({ sqref: 'A1:A5', type: 'cellIs', op: 'between', f: ['1', '9'], fmt });
    expect(highlightRule('greaterThan', 'A1', ['3', 'x'], fmt).f).toEqual(['3']);
    expect(highlightRule('containsText', 'A1', ['an'], fmt)).toMatchObject({ type: 'containsText', text: 'an' });
  });

  it('builds bars, scales and icons in Excel 2010 shapes', () => {
    expect(dataBarRule('A1:A5', '#638EC6')).toMatchObject({ x14: true, minLength: 0, maxLength: 100, cfvo: [{ t: 'autoMin' }, { t: 'autoMax' }] });
    expect(scaleRule('A1', ['#F8696B', '#FFEB84', '#63BE7B']).cfvo).toEqual([{ t: 'min' }, { t: 'percentile', v: '50' }, { t: 'max' }]);
    expect(iconRule('A1', '5Rating').cfvo).toEqual(['0', '20', '40', '60', '80'].map((v) => ({ t: 'percent', v })));
  });

  it('describes rules as the rule manager lists them', () => {
    expect(describeRule({ sqref: 'A1', type: 'cellIs', op: 'between', f: ['1', '9'] })).toBe('Cell value between 1 and 9');
    expect(describeRule({ sqref: 'A1', type: 'top10', rank: 10, percent: true, bottom: true })).toBe('Bottom 10%');
    expect(describeRule({ sqref: 'A1', type: 'timePeriod', period: 'last7Days' })).toBe('Date: last 7 days');
  });
});

describe('drawing', () => {
  it('lays a format over a style: flags on and off, colours, borders', () => {
    expect(overlay({ b: 1, i: 1, color: '#000' }, { b: 0, u: 1, fill: '#FF0000', bb: 'thin #FF0000' })).toEqual({ i: 1, u: 1, color: '#000', fill: '#FF0000', bb: 'thin #FF0000' });
  });

  it('dates today as Excel serials', () => {
    expect(todaySerial(new Date(2026, 10, 22, 23, 30))).toBe(46348);
  });
});
