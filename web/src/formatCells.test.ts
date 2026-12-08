import { describe, expect, it } from 'vitest';
import { numberCode, readCode, type NumberOpts } from './formatCells';

const o = (x: Partial<NumberOpts> = {}): NumberOpts => ({ decimals: 2, thousands: false, negative: 'minus', symbol: '$', pick: '', custom: '', ...x });

describe('number format codes, as Excel builds them', () => {
  it('numbers, with separators and negative styles', () => {
    expect(numberCode('Number', o())).toBe('0.00');
    expect(numberCode('Number', o({ thousands: true, decimals: 0 }))).toBe('#,##0');
    expect(numberCode('Number', o({ negative: 'red' }))).toBe('0.00;[Red]0.00');
    expect(numberCode('Number', o({ negative: 'paren' }))).toBe('0.00_);(0.00)');
    expect(numberCode('Number', o({ negative: 'redParen', thousands: true }))).toBe('#,##0.00_);[Red](#,##0.00)');
  });
  it('currency, accounting, percentage, scientific, text', () => {
    expect(numberCode('Currency', o())).toBe('$#,##0.00');
    expect(numberCode('Currency', o({ symbol: '€', decimals: 0 }))).toBe('"€"#,##0');
    expect(numberCode('Accounting', o())).toBe('_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)');
    expect(numberCode('Percentage', o({ decimals: 1 }))).toBe('0.0%');
    expect(numberCode('Scientific', o())).toBe('0.00E+00');
    expect(numberCode('Text', o())).toBe('@');
    expect(numberCode('Custom', o({ custom: ' 0.0" kg" ' }))).toBe('0.0" kg"');
  });
  it('reads a code back into its category and options', () => {
    for (const [cat, opts] of [
      ['Number', o({ thousands: true, negative: 'redParen', decimals: 1 })],
      ['Currency', o({ symbol: '£', negative: 'red' })],
      ['Accounting', o({ decimals: 0 })],
      ['Percentage', o({ decimals: 0 })],
      ['Scientific', o({ decimals: 3 })],
    ] as const) {
      const code = numberCode(cat, opts);
      const back = readCode(code);
      expect(back.cat).toBe(cat);
      expect(numberCode(back.cat, back.opts)).toBe(code);
    }
    expect(readCode('d mmm yyyy')).toMatchObject({ cat: 'Date', opts: { pick: 'd mmm yyyy' } });
    expect(readCode('h:mm AM/PM').cat).toBe('Time');
    expect(readCode('')).toMatchObject({ cat: 'General' });
    expect(readCode('0.0" kg"')).toMatchObject({ cat: 'Custom', opts: { custom: '0.0" kg"' } });
  });
});
