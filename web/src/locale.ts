// The viewer's short date, which Excel's built-in number formats 14 and 22
// follow ("the system's short date": 11/17/2026 in the US, 17/11/2026 in the UK).

/**
 * The short date of `locale` (the browser's when omitted) as an Excel format
 * code: `m/d/yyyy` for en-US, `dd/mm/yyyy` for en-GB, `d"."m"."yyyy` for de-DE.
 * Day and month take two digits where the locale pads them (it shows 03/02
 * for 3 February). Separators other than `/`, `-` and spaces are quoted, so
 * the engine reads them as literal text.
 */
export function shortDatePattern(locale?: string): string {
  // 3 February: a single-digit day and month show whether they're padded,
  // and day 3 can't be mistaken for month 2.
  const parts = new Intl.DateTimeFormat(locale, { year: 'numeric', month: 'numeric', day: 'numeric' }).formatToParts(
    new Date(2026, 1, 3),
  );
  return parts
    .map((p) => {
      switch (p.type) {
        case 'day':
          return p.value.length > 1 ? 'dd' : 'd';
        case 'month':
          return p.value.length > 1 ? 'mm' : 'm';
        case 'year':
          return p.value.length === 2 ? 'yy' : 'yyyy';
        case 'literal':
          return /^[/\- ]*$/.test(p.value) ? p.value : `"${p.value.replace(/"/g, '')}"`;
        default:
          // Eras, weekdays and the like aren't in a short date; drop them.
          return '';
      }
    })
    .join('');
}
