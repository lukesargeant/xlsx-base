import { describe, expect, it } from 'vitest';
import { countLines } from './wrapText';

// Every character 10px wide.
const m = (s: string) => s.length * 10;

describe('countLines', () => {
  it('fits short text on one line', () => {
    expect(countLines('Tent', 100, m)).toBe(1);
    expect(countLines('', 100, m)).toBe(1);
  });
  it('breaks at spaces', () => {
    expect(countLines('one two three', 70, m)).toBe(2); // "one two" / "three"
    expect(countLines('one two three four', 50, m)).toBe(4);
  });
  it('breaks a word wider than the cell between characters', () => {
    expect(countLines('abcdefghij', 40, m)).toBe(3);
    expect(countLines('hi abcdefghij', 40, m)).toBe(4);
  });
  it('keeps typed line breaks', () => {
    expect(countLines('a\nb\nc', 100, m)).toBe(3);
    expect(countLines('one two\nthree', 50, m)).toBe(3);
  });
});
