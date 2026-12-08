/**
 * Cell references in formula text, for the grid's point mode (clicking cells
 * while typing a formula) and for outlining the references a formula uses.
 *
 * This is a light scanner, not the engine's parser: it only needs to find
 * references and tell where one may be inserted, and it must cope with
 * half-typed formulas (`=SUM(A1,`) that don't parse yet. Its rules follow
 * `tokenize` and `parse_ref` in `engine/src/parse.rs`.
 */

export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

export type Rect = { r0: number; c0: number; r1: number; c1: number };
/** A reference in the text: `text.slice(start, end)` is all of it, sheet prefix included. */
export type RefToken = { start: number; end: number; sheet: string | null; rect: Rect };

/** Zero-based column index to letters: 0 → A, 26 → AA. */
export function colName(c: number): string {
  let s = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/** `A1`, `$B$7`, `aa10` → zero-based position; anything else → null. */
export function parseCell(word: string): { r: number; c: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?([0-9]+)$/.exec(word);
  if (!m) return null;
  const row = Number(m[2]);
  let col = 0;
  for (const ch of m[1].toUpperCase()) col = col * 26 + ch.charCodeAt(0) - 64;
  if (row < 1 || row > MAX_ROWS || col > MAX_COLS) return null;
  return { r: row - 1, c: col - 1 };
}

/** Sheet names that could be read as something else need quotes: `'Q1 Sales'!A1`, `'A1'!B2`. */
export function quoteSheetName(name: string): string {
  const plain =
    /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !parseCell(name) && !/^(true|false)$/i.test(name);
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}

/** How a reference is written: `B2`, `A1:B3`, `Data!B2`, `'Q1 Sales'!A1:A9`. */
export function refText(rect: Rect, sheet: string | null = null): string {
  const r0 = Math.min(rect.r0, rect.r1);
  const r1 = Math.max(rect.r0, rect.r1);
  const c0 = Math.min(rect.c0, rect.c1);
  const c1 = Math.max(rect.c0, rect.c1);
  const a = `${colName(c0)}${r0 + 1}`;
  const b = `${colName(c1)}${r1 + 1}`;
  return `${sheet === null ? '' : `${quoteSheetName(sheet)}!`}${a === b ? a : `${a}:${b}`}`;
}

const isWordStart = (ch: string) => /[A-Za-z$_]/.test(ch);
const isWordChar = (ch: string) => /[A-Za-z0-9$_.]/.test(ch);
const isSpace = (ch: string) => /\s/.test(ch);

/** End of the word starting at `i`. */
function wordEnd(text: string, i: number): number {
  while (i < text.length && isWordChar(text[i])) i++;
  return i;
}

/** End of a quoted run (`"…"` or `'…'`, doubled to escape) starting at `i`, or -1 if it's unterminated. */
function quotedEnd(text: string, i: number): number {
  const q = text[i];
  for (let j = i + 1; j < text.length; j++) {
    if (text[j] !== q) continue;
    if (text[j + 1] === q) j++;
    else return j + 1;
  }
  return -1;
}

/**
 * A cell or range at `i` (after any sheet prefix): `A1`, or `A1:B3` with
 * optional spaces around the colon, as the engine allows. A word followed by
 * `(` is a function name (`LOG10(`), not a reference.
 */
function cellOrRange(text: string, i: number): { end: number; rect: Rect } | null {
  if (i >= text.length || !isWordStart(text[i])) return null;
  const e = wordEnd(text, i);
  let k = e;
  while (k < text.length && isSpace(text[k])) k++;
  if (text[k] === '(' || text[e] === '!') return null;
  const a = parseCell(text.slice(i, e));
  if (!a) return null;
  const rect = { r0: a.r, c0: a.c, r1: a.r, c1: a.c };
  if (text[k] === ':') {
    let j = k + 1;
    while (j < text.length && isSpace(text[j])) j++;
    if (j < text.length && isWordStart(text[j])) {
      const e2 = wordEnd(text, j);
      const b = parseCell(text.slice(j, e2));
      if (b && text[e2] !== '(' && text[e2] !== '!') {
        return {
          end: e2,
          rect: { r0: Math.min(a.r, b.r), c0: Math.min(a.c, b.c), r1: Math.max(a.r, b.r), c1: Math.max(a.c, b.c) },
        };
      }
    }
  }
  return { end: e, rect };
}

/** Every reference in a formula (text starting with `=`), in order. Other text has none. */
export function findRefs(text: string): RefToken[] {
  const out: RefToken[] = [];
  if (!text.startsWith('=')) return out;
  let i = 1;
  while (i < text.length) {
    const ch = text[i];
    if (ch === '"') {
      const e = quotedEnd(text, i);
      if (e < 0) break;
      i = e;
    } else if (ch === "'") {
      // A quoted sheet name: 'Q1 Sales'!A1.
      const e = quotedEnd(text, i);
      if (e < 0) break;
      const ref = text[e] === '!' ? cellOrRange(text, e + 1) : null;
      if (ref) out.push({ start: i, end: ref.end, sheet: text.slice(i + 1, e - 1).replace(/''/g, "'"), rect: ref.rect });
      i = ref ? ref.end : e;
    } else if (ch === '#') {
      // An error value such as #REF! (its `!` isn't a sheet separator).
      i++;
      while (i < text.length && /[A-Za-z0-9/!?]/.test(text[i])) i++;
    } else if (/[0-9.]/.test(ch)) {
      // A number, including 1.5E+3, so its digits aren't read as part of a reference.
      i++;
      while (i < text.length && /[0-9.]/.test(text[i])) i++;
      if (/[eE]/.test(text[i] ?? '') && /^[eE][+-]?[0-9]/.test(text.slice(i, i + 3))) {
        i += /[+-]/.test(text[i + 1]) ? 2 : 1;
        while (i < text.length && /[0-9]/.test(text[i])) i++;
      }
    } else if (isWordStart(ch)) {
      const e = wordEnd(text, i);
      if (text[e] === '!') {
        const ref = cellOrRange(text, e + 1);
        if (ref) out.push({ start: i, end: ref.end, sheet: text.slice(i, e), rect: ref.rect });
        i = ref ? ref.end : e + 1;
      } else {
        const ref = cellOrRange(text, i);
        if (ref) out.push({ start: i, end: ref.end, sheet: null, rect: ref.rect });
        i = ref ? ref.end : e;
      }
    } else i++;
  }
  return out;
}

/**
 * Whether clicking a cell should insert its reference at `caret`: the text is
 * a formula, the caret isn't inside a string or quoted sheet name, and the
 * last thing before it (ignoring spaces) is `=`, an operator, `(`, `,` or `:`.
 * After `%`, `)`, a number or a reference, Excel ends the edit instead.
 */
export function canInsertRef(text: string, caret: number): boolean {
  if (!text.startsWith('=') || caret < 1 || caret > text.length) return false;
  // Skip strings and quoted names that end before the caret.
  for (let i = 1; i < caret; ) {
    const ch = text[i];
    if (ch === '"' || ch === "'") {
      const e = quotedEnd(text, i);
      if (e < 0 || e > caret) return false;
      i = e;
    } else i++;
  }
  let j = caret - 1;
  while (j > 0 && isSpace(text[j])) j--;
  return '=+-*/^&<>(,:'.includes(text[j]);
}
