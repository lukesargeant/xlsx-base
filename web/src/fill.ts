// AutoFill: what dragging the fill handle writes, after Excel's rules. One
// row or column of the selection is the source; the cells dragged over
// continue it. Pure, so it's unit tested (fill.test.ts).
//
// Excel's rules, as far as xlsx-base follows them:
// - Two or more numbers continue their linear trend (a least-squares line,
//   so 1, 2, 4 continues 5.17, 6.67…; 1, 3 continues 5, 7).
// - One number is copied, unless it's a date: dates count on by a day.
// - Text ending in a number counts on (Item 1, Item 2…; Q09, Q10), by the
//   step between the source cells when there are several.
// - Month and weekday names follow their lists (Jan, Feb…; Monday, Tuesday…),
//   keeping how they were written (JAN, jan, Jan).
// - Anything else repeats, formulas with their references moved, as a paste
//   would move them. Number formats and cell styles always repeat.

export type FillCell = { input: string; fmt: string; style: string };

/** Excel's built-in custom lists. */
const LISTS = [
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
  ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
  ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
];

const isFormula = (s: string) => s.startsWith('=') && s.length > 1;
const asNumber = (s: string): number | null => {
  const t = s.trim();
  if (!/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) return null;
  return Number(t);
};
/** A number format that shows a date (days, months or years), not a time or plain number. */
const isDateFormat = (fmt: string) => {
  // Literal text, escapes, colours and AM/PM don't count; a day, year or month name does.
  const code = fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]|AM\/PM|A\/P/gi, '');
  return /[dy]|mmm/i.test(code);
};
/** Excel shows 15 significant digits: trim the float noise a trend leaves. */
const tidy = (v: number) => String(Number(v.toPrecision(15)));

/** The least-squares line through (0, ys[0]), (1, ys[1])…: value at x. */
function trend(ys: number[]): (x: number) => number {
  const n = ys.length;
  const mx = (n - 1) / 2;
  const my = ys.reduce((a, b) => a + b, 0) / n;
  let num = 0;
  let den = 0;
  ys.forEach((y, x) => {
    num += (x - mx) * (y - my);
    den += (x - mx) ** 2;
  });
  const slope = den ? num / den : 0;
  return (x) => my + slope * (x - mx);
}

/** A list item's case: as listed, all capitals, or all lower case. */
function caseOf(s: string): (t: string) => string {
  if (s === s.toUpperCase() && s !== s.toLowerCase()) return (t) => t.toUpperCase();
  if (s === s.toLowerCase()) return (t) => t.toLowerCase();
  return (t) => t;
}

/**
 * The inputs for the cells after (or, `backward`, before) `src`: `count` of
 * them, nearest first. `shift(input, steps)` moves a formula's relative
 * references `steps` cells along the fill direction (negative: back).
 */
export function fillLine(src: FillCell[], count: number, backward: boolean, shift: (input: string, steps: number) => string): FillCell[] {
  const n = src.length;
  // Position of the j-th filled cell, counting the source as 0…n-1.
  const pos = (j: number) => (backward ? -1 - j : n + j);
  const at = (p: number) => src[((p % n) + n) % n];
  const repeat = (p: number): string => {
    const s = at(p).input;
    return isFormula(s) ? shift(s, p - (((p % n) + n) % n)) : s;
  };
  const series = seriesOf(src);
  return Array.from({ length: count }, (_, j) => {
    const p = pos(j);
    const { fmt, style } = at(p);
    return { input: series ? series(p) : repeat(p), fmt, style };
  });
}

/** A function from position to input if the source is a series Excel would continue, else null. */
function seriesOf(src: FillCell[]): ((p: number) => string) | null {
  const n = src.length;
  const inputs = src.map((c) => c.input);
  if (inputs.some((s) => s === '' || isFormula(s))) return null;

  const nums = inputs.map(asNumber);
  if (nums.every((v) => v !== null)) {
    const ys = nums as number[];
    if (n === 1) return isDateFormat(src[0].fmt) ? (p) => tidy(ys[0] + p) : null;
    const f = trend(ys);
    return (p) => tidy(f(p));
  }

  // Month and day names, all from one list.
  for (const list of LISTS) {
    const idx = inputs.map((s) => list.findIndex((t) => t.toLowerCase() === s.toLowerCase()));
    if (idx.every((i) => i >= 0)) {
      const step = n === 1 ? 1 : Math.round(trend(idx)(1) - trend(idx)(0));
      const look = caseOf(inputs[0]);
      const L = list.length;
      return (p) => look(list[((((idx[0] + step * p) % L) + L) % L)]);
    }
  }

  // Text ending in a whole number, all with the same text before it.
  const parts = inputs.map((s) => /^(.*?)(\d+)$/s.exec(s));
  if (parts.every((m) => m && m[1] === parts[0]![1] && m[1] !== '')) {
    const prefix = parts[0]![1];
    const width = parts[0]![2].length;
    const ys = parts.map((m) => Number(m![2]));
    const f = n === 1 ? (p: number) => ys[0] + p : trend(ys);
    return (p) => prefix + String(Math.abs(Math.round(f(p)))).padStart(width, '0');
  }
  return null;
}
