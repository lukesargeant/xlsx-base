import { describe, expect, it } from 'vitest';
import { canInsertRef, colName, findRefs, parseCell, quoteSheetName, refText } from './refs';

/** The text of each reference found, for compact assertions. */
const found = (f: string) => findRefs(f).map((t) => f.slice(t.start, t.end));

describe('canInsertRef', () => {
  const at = (withCaret: string) => {
    const i = withCaret.indexOf('|');
    return canInsertRef(withCaret.replace('|', ''), i);
  };

  it('allows a reference after =, operators, ( , and :', () => {
    for (const f of ['=|', '=1+|', '=A1-|', '=2*|', '=2/|', '=2^|', '="a"&|', '=A1<|', '=A1>|', '=A1=|', '=SUM(|', '=SUM(A1,|', '=SUM(A1:|', '=A1<>|', '=A1>=|']) {
      expect(at(f), f).toBe(true);
    }
  });

  it('ignores spaces before the caret', () => {
    expect(at('=SUM(A1, |')).toBe(true);
    expect(at('= |')).toBe(true);
    expect(at('=A1 |')).toBe(false);
  });

  it('refuses after a value, reference, ) or %', () => {
    for (const f of ['=1|', '=A1|', '=SUM(A1)|', '=50%|', '="x"|', '=Data!|', '=SUM|', '=TRUE|']) {
      expect(at(f), f).toBe(false);
    }
  });

  it('refuses inside a word, a string or a quoted sheet name', () => {
    expect(at('=A|1')).toBe(false);
    expect(at('="a+|b"')).toBe(false);
    expect(at('="(|')).toBe(false);
    expect(at("='Q1 (|Sales'!A1")).toBe(false);
  });

  it('allows after a string that is closed', () => {
    expect(at('="a+b"&|')).toBe(true);
    expect(at('=IF(A1="x",|')).toBe(true);
  });

  it('only applies to formulas', () => {
    expect(at('1+|')).toBe(false);
    expect(at('|=')).toBe(false);
    expect(canInsertRef('=', 5)).toBe(false);
  });
});

describe('findRefs', () => {
  it('finds cells and ranges with their positions', () => {
    const t = findRefs('=SUM(A1:B3)+C$4');
    expect(t).toEqual([
      { start: 5, end: 10, sheet: null, rect: { r0: 0, c0: 0, r1: 2, c1: 1 } },
      { start: 12, end: 15, sheet: null, rect: { r0: 3, c0: 2, r1: 3, c1: 2 } },
    ]);
  });

  it('normalises backwards ranges and allows spaces around the colon', () => {
    expect(findRefs('=B3:A1')[0].rect).toEqual({ r0: 0, c0: 0, r1: 2, c1: 1 });
    expect(found('=SUM(A1 : B2)')).toEqual(['A1 : B2']);
  });

  it('includes sheet prefixes, plain and quoted', () => {
    const t = findRefs("=Data!B2+'Q1 Sales'!A1:A9+'It''s'!C3");
    expect(t.map((x) => x.sheet)).toEqual(['Data', 'Q1 Sales', "It's"]);
    expect(found("=Data!B2+'Q1 Sales'!A1:A9+'It''s'!C3")).toEqual(['Data!B2', "'Q1 Sales'!A1:A9", "'It''s'!C3"]);
  });

  it('skips function names, strings, numbers, errors and names', () => {
    expect(found('=LOG10(A1)')).toEqual(['A1']);
    expect(found('=LOG10 (2)')).toEqual([]);
    expect(found('="A1"&B1')).toEqual(['B1']);
    expect(found('=1E5+2.5e-3+A2')).toEqual(['A2']);
    expect(found('=#REF!+B1')).toEqual(['B1']);
    expect(found('=TRUE+ABCD1+XFE1+A0+A1048577')).toEqual([]);
    expect(found('=XFD1048576')).toEqual(['XFD1048576']);
  });

  it('copes with half-typed formulas', () => {
    expect(found('=SUM(A1,')).toEqual(['A1']);
    expect(found('=A1:')).toEqual(['A1']);
    expect(found('=Data!')).toEqual([]);
    expect(found('=A1&"unterminated B2')).toEqual(['A1']);
    expect(found("='Q1 Sal")).toEqual([]);
  });

  it('finds nothing in plain text', () => {
    expect(findRefs('A1+B2')).toEqual([]);
  });
});

describe('writing references', () => {
  it('names columns', () => {
    expect([0, 25, 26, 701, 702, 16383].map(colName)).toEqual(['A', 'Z', 'AA', 'ZZ', 'AAA', 'XFD']);
  });

  it('parses cells as the engine does', () => {
    expect(parseCell('$b$7')).toEqual({ r: 6, c: 1 });
    expect(parseCell('ABCD1')).toBeNull();
    expect(parseCell('A')).toBeNull();
  });

  it('quotes sheet names the way the engine does', () => {
    expect(quoteSheetName('Data')).toBe('Data');
    expect(quoteSheetName('Sheet_2.v1')).toBe('Sheet_2.v1');
    expect(quoteSheetName('Q1 Sales')).toBe("'Q1 Sales'");
    expect(quoteSheetName("It's")).toBe("'It''s'");
    expect(quoteSheetName('A1')).toBe("'A1'");
    expect(quoteSheetName('true')).toBe("'true'");
    expect(quoteSheetName('2024')).toBe("'2024'");
    expect(quoteSheetName('Café')).toBe("'Café'");
  });

  it('writes cells, ranges and sheet prefixes', () => {
    expect(refText({ r0: 1, c0: 1, r1: 1, c1: 1 })).toBe('B2');
    expect(refText({ r0: 2, c0: 1, r1: 0, c1: 0 })).toBe('A1:B3');
    expect(refText({ r0: 1, c0: 1, r1: 1, c1: 1 }, 'Data')).toBe('Data!B2');
    expect(refText({ r0: 0, c0: 0, r1: 0, c1: 0 }, 'Q1 Sales')).toBe("'Q1 Sales'!A1");
  });

  it('round-trips through findRefs', () => {
    const rect = { r0: 4, c0: 2, r1: 9, c1: 27 };
    const f = `=SUM(${refText(rect, 'Q1 Sales')})`;
    expect(findRefs(f)).toEqual([{ start: 5, end: f.length - 1, sheet: 'Q1 Sales', rect }]);
  });
});
