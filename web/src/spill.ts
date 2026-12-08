// How far text runs on into empty cells to its right. Excel covers the
// gridlines only as far as the text reaches; covering every empty neighbour
// up to the edge of the view hid the vertical gridlines across the rest of
// the row after any text entry.

/** Room a cell's text loses to its padding (5px each side), matching `.cell`. */
export const CELL_PADDING = 10;

/**
 * Columns a text `textWidth` pixels wide spans, starting with its own: 1
 * while it fits, then one more for each empty neighbour it needs, stopping
 * at `maxSpan` (the first non-empty or merged neighbour, or the view's edge).
 * `width(i)` is the width of the i-th column from the text's own (0).
 */
export function spillSpan(textWidth: number, width: (i: number) => number, maxSpan: number): number {
  let span = 1;
  let room = width(0) - CELL_PADDING;
  while (room < textWidth && span < maxSpan) {
    room += width(span);
    span++;
  }
  return span;
}
