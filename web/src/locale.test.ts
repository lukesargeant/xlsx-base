import { describe, expect, it } from 'vitest';
import { shortDatePattern } from './locale';

describe('shortDatePattern', () => {
  it('gives Excel US default for en-US', () => {
    expect(shortDatePattern('en-US')).toBe('m/d/yyyy');
  });
  it('puts the day first, padded, for en-GB', () => {
    expect(shortDatePattern('en-GB')).toBe('dd/mm/yyyy');
  });
  it('quotes dots', () => {
    expect(shortDatePattern('de-DE')).toBe('d"."m"."yyyy');
  });
  it('puts the year first where the locale does', () => {
    expect(shortDatePattern('ja-JP')).toBe('yyyy/m/d');
    expect(shortDatePattern('sv-SE')).toBe('yyyy-mm-dd');
  });
  it('gives something for the default locale', () => {
    expect(shortDatePattern()).toMatch(/d/);
  });
});
