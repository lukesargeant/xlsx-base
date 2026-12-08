import { describe, expect, it } from 'vitest';
import { fillLine, type FillCell } from './fill';

const c = (input: string, fmt = '', style = ''): FillCell => ({ input, fmt, style });
const inputs = (src: FillCell[], count: number, backward = false) =>
  fillLine(src, count, backward, (s, k) => `${s}@${k}`).map((x) => x.input);

describe('AutoFill', () => {
  it('continues the linear trend of two or more numbers', () => {
    expect(inputs([c('1'), c('3')], 3)).toEqual(['5', '7', '9']);
    expect(inputs([c('10'), c('20'), c('30')], 2)).toEqual(['40', '50']);
    // A least-squares line, as Excel's: 1, 2, 4 isn't doubling.
    expect(inputs([c('1'), c('2'), c('4')], 1)).toEqual(['5.33333333333333']);
    expect(inputs([c('0.1'), c('0.2')], 2)).toEqual(['0.3', '0.4']);
    expect(inputs([c('1'), c('3')], 2, true)).toEqual(['-1', '-3']);
  });
  it('copies one number, but counts dates on by a day', () => {
    expect(inputs([c('7')], 3)).toEqual(['7', '7', '7']);
    expect(inputs([c('46000', 'd mmm yyyy')], 2)).toEqual(['46001', '46002']);
    expect(inputs([c('46000', 'm/d/yyyy')], 1, true)).toEqual(['45999']);
    expect(inputs([c('5', '#,##0.00')], 1)).toEqual(['5']);
    expect(inputs([c('0.5', 'h:mm AM/PM')], 1)).toEqual(['0.5']);
  });
  it('counts on text that ends in a number, keeping leading zeros', () => {
    expect(inputs([c('Item 1')], 3)).toEqual(['Item 2', 'Item 3', 'Item 4']);
    expect(inputs([c('Q09')], 2)).toEqual(['Q10', 'Q11']);
    expect(inputs([c('Week 2'), c('Week 4')], 2)).toEqual(['Week 6', 'Week 8']);
  });
  it('follows month and weekday names in their case, wrapping round', () => {
    expect(inputs([c('Nov')], 3)).toEqual(['Dec', 'Jan', 'Feb']);
    expect(inputs([c('MONDAY')], 2)).toEqual(['TUESDAY', 'WEDNESDAY']);
    expect(inputs([c('jan'), c('mar')], 2)).toEqual(['may', 'jul']);
    expect(inputs([c('Mar')], 2, true)).toEqual(['Feb', 'Jan']);
  });
  it('repeats anything else, moving formulas as a paste would', () => {
    expect(inputs([c('a'), c('b')], 3)).toEqual(['a', 'b', 'a']);
    expect(inputs([c('=A1'), c('x')], 3)).toEqual(['=A1@2', 'x', '=A1@4']);
    expect(inputs([c('=A1')], 2, true)).toEqual(['=A1@-1', '=A1@-2']);
    expect(inputs([c('1'), c('')], 2)).toEqual(['1', '']);
  });
  it('repeats formats and styles', () => {
    const out = fillLine([c('1', '0%', 's1'), c('2', '', 's2')], 3, false, (s) => s);
    expect(out.map((x) => [x.fmt, x.style])).toEqual([['0%', 's1'], ['', 's2'], ['0%', 's1']]);
  });
});
