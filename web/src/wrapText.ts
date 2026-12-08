// How many lines wrapped text takes in a cell, for growing its row as Excel
// does. Lines break at spaces where they can, inside a word only when it's
// wider than the cell alone, and at typed line breaks (Alt+Enter).

/** Lines `text` takes at `width` pixels, with `measure` giving a string's width. */
export function countLines(text: string, width: number, measure: (s: string) => number): number {
  if (width <= 0) return Math.max(1, text.split('\n').length);
  let lines = 0;
  for (const para of text.split('\n')) {
    lines++;
    let line = '';
    for (const word of para.split(/(?<= )/)) {
      const tried = line + word;
      if (line === '' || measure(tried.trimEnd()) <= width) line = tried;
      else {
        lines++;
        line = word;
      }
      // A word wider than the cell on its own breaks between characters.
      while (line.length > 1 && measure(line.trimEnd()) > width) {
        let fit = 1;
        while (fit < line.length && measure(line.slice(0, fit + 1)) <= width) fit++;
        line = line.slice(fit);
        lines++;
      }
    }
  }
  return lines;
}
