// Charts over the grid: drawn as SVG in a layer above the cells, positioned
// by their anchors (so they scroll with the sheet and follow row and column
// sizes), selected, moved and resized with handles, and edited from a small
// panel. The engine holds the charts (engine/src/chart.rs); every change here
// is an operation (`add_chart`, `set_chart`, `move_chart`, `delete_chart`).
// No chart library: the shapes Excel's default charts draw are simple enough.

import { op, type Op } from './ops';

import type { AnchorT, ChartKind, ChartObject, DataT, Grouping, LegendPos, MarkerT, SeriesT, SeriesView } from './chartTypes';

export type { AnchorT, ChartKind, ChartObject, DataT, Grouping, LegendPos, MarkerT, SeriesT, SeriesView } from './chartTypes';

/** EMU per pixel at 96 dpi. */
export const EMU = 9525;

// ---- Guessing series from a selection, as Excel does -----------------------------------

export type CellKind = 'n' | 't' | '';
export type Rect = { r0: number; c0: number; r1: number; c1: number };

/** Excel's "current region": the block of filled cells around a cell, grown until bordered by empty rows and columns. */
export function currentRegion(r: number, c: number, filled: (r: number, c: number) => boolean, limit = 10_000): Rect {
  const box = { r0: r, c0: c, r1: r, c1: c };
  for (let grew = true; grew; ) {
    grew = false;
    const rowHas = (row: number) => {
      for (let x = Math.max(0, box.c0 - 1); x <= box.c1 + 1; x++) if (filled(row, x)) return true;
      return false;
    };
    const colHas = (col: number) => {
      for (let y = Math.max(0, box.r0 - 1); y <= box.r1 + 1; y++) if (filled(y, col)) return true;
      return false;
    };
    if (box.r0 > 0 && rowHas(box.r0 - 1)) (box.r0--, (grew = true));
    if (box.r1 - box.r0 < limit && rowHas(box.r1 + 1)) (box.r1++, (grew = true));
    if (box.c0 > 0 && colHas(box.c0 - 1)) (box.c0--, (grew = true));
    if (box.c1 - box.c0 < limit && colHas(box.c1 + 1)) (box.c1++, (grew = true));
  }
  return box;
}

const colName = (c: number) => {
  let n = c + 1;
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
};

/** A sheet name as formulas write it: quoted unless it's a plain name (see `quote_sheet_name`). */
export function quoteSheet(name: string): string {
  const plain = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}[0-9]+$/.test(name) && !/^(true|false)$/i.test(name);
  return plain ? name : `'${name.replace(/'/g, "''")}'`;
}

/** `Sheet1!$A$2:$A$5`, as series formulas name their cells. */
export function absRef(sheet: string, r0: number, c0: number, r1 = r0, c1 = c0): string {
  const one = (r: number, c: number) => `$${colName(c)}$${r + 1}`;
  return `${quoteSheet(sheet)}!${one(r0, c0)}${r1 !== r0 || c1 !== c0 ? `:${one(r1, c1)}` : ''}`;
}

/**
 * Series for a chart of `rect`, by Excel's rules: a first row of labels names
 * the series, a first column of labels gives the categories (an empty
 * top-left cell means both), and series run down the columns when there are
 * at least as many rows as columns, across the rows otherwise. For scatter
 * charts the first column (or row) of numbers is the x values.
 */
export function guessSeries(rect: Rect, kind: (r: number, c: number) => CellKind, sheet: string, chart: ChartKind = 'column'): SeriesT[] {
  const { r0, c0, r1, c1 } = rect;
  const labels = (cells: [number, number][]) => cells.length > 0 && cells.every(([r, c]) => kind(r, c) !== 'n') && cells.some(([r, c]) => kind(r, c) === 't');
  const span = (a: number, b: number) => Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i);
  const corner = kind(r0, c0) === '';
  const multi = { rows: r1 > r0, cols: c1 > c0 };
  let header = multi.rows && (corner || labels(span(c0 + 1, c1).map((c) => [r0, c])));
  const labelCol = multi.cols && (corner || labels(span(r0 + (header ? 1 : 0), r1).map((r) => [r, c0])));
  // A text corner over a column of labels is the labels' own heading.
  if (!header && labelCol && multi.rows && kind(r0, c0) === 't' && labels(span(c0 + 1, c1).map((c) => [r0, c]))) header = true;
  const dr0 = r0 + (header ? 1 : 0);
  const dc0 = c0 + (labelCol ? 1 : 0);
  if (dr0 > r1 || dc0 > c1) return [];
  const byCols = r1 - dr0 + 1 >= c1 - dc0 + 1;
  const ref = (a: number, b: number, c: number, d: number): DataT => ({ f: absRef(sheet, a, b, c, d), num: false, cache: [] });
  const series: SeriesT[] = [];
  if (byCols) {
    const cats = labelCol ? ref(dr0, c0, r1, c0) : null;
    let first = dc0;
    let xs = cats;
    if (chart === 'scatter' && !labelCol && c1 > dc0) {
      xs = ref(dr0, dc0, r1, dc0);
      first = dc0 + 1;
    }
    for (let c = first; c <= c1; c++) series.push({ name: header ? ref(r0, c, r0, c) : null, cat: chart === 'scatter' ? xs : cats, val: ref(dr0, c, r1, c) });
  } else {
    const cats = header ? ref(r0, dc0, r0, c1) : null;
    let first = dr0;
    let xs = cats;
    if (chart === 'scatter' && !header && r1 > dr0) {
      xs = ref(dr0, dc0, dr0, c1);
      first = dr0 + 1;
    }
    for (let r = first; r <= r1; r++) series.push({ name: labelCol ? ref(r, c0, r, c0) : null, cat: chart === 'scatter' ? xs : cats, val: ref(r, dc0, r, c1) });
  }
  return series;
}

// ---- Geometry -------------------------------------------------------------------------------

/** The grid's layout, in sheet pixels. */
export interface Geo {
  colX(c: number): number;
  rowY(r: number): number;
  colAt(x: number): number;
  rowAt(y: number): number;
}

export type Box = { x: number; y: number; w: number; h: number };

const pointOf = (g: Geo, m: MarkerT) => ({ x: g.colX(m[0]) + m[1] / EMU, y: g.rowY(m[2]) + m[3] / EMU });

/** Where an anchor puts its object on the sheet. */
export function anchorBox(a: AnchorT, g: Geo): Box {
  if (a.type === 'two') {
    const p = pointOf(g, a.from);
    const q = pointOf(g, a.to);
    return { x: p.x, y: p.y, w: Math.max(0, q.x - p.x), h: Math.max(0, q.y - p.y) };
  }
  const p = a.type === 'one' ? pointOf(g, a.from) : { x: a.pos[0] / EMU, y: a.pos[1] / EMU };
  return { x: p.x, y: p.y, w: a.ext[0] / EMU, h: a.ext[1] / EMU };
}

function markerAt(g: Geo, x: number, y: number): MarkerT {
  const c = g.colAt(Math.max(0, x));
  const r = g.rowAt(Math.max(0, y));
  return [c, Math.max(0, Math.round((x - g.colX(c)) * EMU)), r, Math.max(0, Math.round((y - g.rowY(r)) * EMU))];
}

/** An anchor of the same kind as `like` that puts the object at `b`. */
export function boxAnchor(b: Box, like: AnchorT, g: Geo): AnchorT {
  const ext: [number, number] = [Math.round(b.w * EMU), Math.round(b.h * EMU)];
  if (like.type === 'abs') return { type: 'abs', pos: [Math.round(b.x * EMU), Math.round(b.y * EMU)], ext };
  const from = markerAt(g, b.x, b.y);
  if (like.type === 'one') return { type: 'one', from, ext };
  const out: AnchorT = { type: 'two', from, to: markerAt(g, b.x + b.w, b.y + b.h) };
  if (like.edit) out.edit = like.edit;
  return out;
}

// ---- Drawing --------------------------------------------------------------------------------

/** Office's theme accents, the colours Excel gives series in order. */
export const PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300'];
const INK = '#595959';
const GRID = '#D9D9D9';

const xesc = (s: string) => s.replace(/[&<>"]/g, (ch) => `&${({ '&': 'amp', '<': 'lt', '>': 'gt', '"': 'quot' })[ch]};`);

/** Round axis steps (1, 2, 2.5, 5 × 10ⁿ) covering [lo, hi] in about `n` steps, as Excel's automatic axis does. */
export function niceTicks(lo: number, hi: number, n = 5): number[] {
  if (!isFinite(lo) || !isFinite(hi)) return [0, 1];
  if (lo === hi) {
    if (lo === 0) return [0, 1];
    lo = Math.min(0, lo);
    hi = Math.max(0, hi);
  }
  const raw = (hi - lo) / n;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw) ?? 10 * mag;
  const start = Math.floor(lo / step + 1e-9) * step;
  const out: number[] = [];
  for (let v = start; v <= hi + step * 1e-9 || out.length < 2; v += step) out.push(Math.round(v / step) * step);
  if (out[out.length - 1] < hi - 1e-9) out.push(out[out.length - 1] + step);
  return out;
}

const tickText = (v: number, percent: boolean) => {
  if (percent) return `${Math.round(v * 100)}%`;
  const a = Math.abs(v);
  if (a >= 1e6) return `${+(v / 1e6).toFixed(2)}M`;
  return a >= 1000 ? v.toLocaleString('en-US', { maximumFractionDigits: 2 }) : String(+v.toFixed(6));
};

const text = (x: number, y: number, s: string, o: { size?: number; anchor?: string; fill?: string; weight?: number; rotate?: boolean } = {}) =>
  `<text x="${x.toFixed(1)}" y="${y.toFixed(1)}" font-size="${o.size ?? 11}" text-anchor="${o.anchor ?? 'middle'}" fill="${o.fill ?? INK}"${o.weight ? ` font-weight="${o.weight}"` : ''}${o.rotate ? ` transform="rotate(-90 ${x.toFixed(1)} ${y.toFixed(1)})"` : ''}>${xesc(s)}</text>`;

/** Shorten a label to fit `px` pixels at about 6 pixels a character. */
const fit = (s: string, px: number) => (s.length * 6 <= px ? s : s.slice(0, Math.max(1, Math.floor(px / 6) - 1)) + '…');

/** The SVG for a chart (or a placeholder for an object xlsx-base doesn't draw), `w` × `h` pixels. */
export function chartSvg(o: ChartObject, w: number, h: number): string {
  const open = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" font-family="Calibri, Carlito, 'Segoe UI', sans-serif">`;
  if (o.opaque !== undefined || !o.view || !o.kind) {
    const label = o.name ? `${o.opaque ?? 'Object'} · ${o.name}` : (o.opaque ?? 'Object');
    return `${open}<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" fill="#F2F2F2" stroke="#A6A6A6" stroke-dasharray="4 3"/>${text(w / 2, h / 2 + 4, fit(label, w - 8), { fill: '#7F7F7F' })}</svg>`;
  }
  const kind = o.kind;
  const grouping = o.grouping ?? 'clustered';
  const series = o.view.series;
  let body = '';
  let top = 8;
  if (o.view.title) {
    body += text(w / 2, 24, fit(o.view.title, w - 16), { size: 14 });
    top = 36;
  }
  // The legend: series names, or categories for pies and doughnuts.
  const round = kind === 'pie' || kind === 'doughnut';
  const entries = round ? (series[0]?.cats.length ? series[0].cats : (series[0]?.vals ?? []).map((_, i) => String(i + 1))) : series.map((s, i) => s.name || `Series${i + 1}`);
  const legend = o.legend ?? null;
  let plot = { x: 8, y: top, w: w - 16, h: h - top - 8 };
  if (legend && entries.length) {
    const sw = (i: number) => `<rect width="8" height="8" fill="${PALETTE[i % PALETTE.length]}"/>`;
    if (legend === 'b' || legend === 't') {
      const widths = entries.map((e) => Math.min(120, e.length * 6) + 18);
      let x = (w - widths.reduce((a, b) => a + b, 0)) / 2;
      const y = legend === 'b' ? h - 14 : top + 2;
      body += entries
        .map((e, i) => {
          const g = `<g transform="translate(${x.toFixed(1)},${y - 7})">${sw(i)}${text(12, 8, fit(e, 120), { anchor: 'start', size: 10 })}</g>`;
          x += widths[i];
          return g;
        })
        .join('');
      plot = legend === 'b' ? { ...plot, h: plot.h - 18 } : { ...plot, y: plot.y + 18, h: plot.h - 18 };
    } else {
      const lw = Math.min(110, Math.max(...entries.map((e) => e.length * 6)) + 22);
      const x = legend === 'l' ? 8 : w - lw - 4;
      const y0 = legend === 'tr' ? top : top + (plot.h - entries.length * 16) / 2;
      body += entries.map((e, i) => `<g transform="translate(${x},${(y0 + i * 16).toFixed(1)})">${sw(i)}${text(12, 8, fit(e, lw - 18), { anchor: 'start', size: 10 })}</g>`).join('');
      plot = legend === 'l' ? { ...plot, x: plot.x + lw, w: plot.w - lw } : { ...plot, w: plot.w - lw };
    }
  }
  body += round ? drawRound(kind, series[0], plot) : drawAxes(o, kind, grouping, series, plot);
  return `${open}<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" fill="#FFFFFF" stroke="#D9D9D9"/>${body}</svg>`;
}

function drawRound(kind: ChartKind, s: SeriesView | undefined, p: Box): string {
  const vals = (s?.vals ?? []).map((v) => (v && v > 0 ? v : 0));
  const total = vals.reduce((a, b) => a + b, 0);
  if (!total) return '';
  const r = Math.max(4, Math.min(p.w, p.h) / 2 - 4);
  const cx = p.x + p.w / 2;
  const cy = p.y + p.h / 2;
  const inner = kind === 'doughnut' ? r * 0.5 : 0;
  // Excel starts at twelve o'clock and goes clockwise.
  let a = -Math.PI / 2;
  const pt = (rad: number, ang: number) => `${(cx + rad * Math.cos(ang)).toFixed(2)},${(cy + rad * Math.sin(ang)).toFixed(2)}`;
  return vals
    .map((v, i) => {
      if (!v) return '';
      const sweep = (v / total) * Math.PI * 2;
      const b = a + Math.min(sweep, Math.PI * 2 - 1e-4);
      const large = sweep > Math.PI ? 1 : 0;
      const d = inner
        ? `M${pt(r, a)}A${r},${r} 0 ${large} 1 ${pt(r, b)}L${pt(inner, b)}A${inner},${inner} 0 ${large} 0 ${pt(inner, a)}Z`
        : `M${cx.toFixed(2)},${cy.toFixed(2)}L${pt(r, a)}A${r},${r} 0 ${large} 1 ${pt(r, b)}Z`;
      a += sweep;
      return `<path d="${d}" fill="${PALETTE[i % PALETTE.length]}" stroke="#FFFFFF" stroke-width="1"/>`;
    })
    .join('');
}

function drawAxes(o: ChartObject, kind: ChartKind, grouping: Grouping, series: SeriesView[], p: Box): string {
  const horizontal = kind === 'bar';
  const percent = grouping === 'percent' && kind !== 'scatter' && kind !== 'line' ? true : grouping === 'percent';
  const n = Math.max(0, ...series.map((s) => s.vals.length));
  const cats = series.find((s) => s.cats.some((c) => c))?.cats ?? [];
  const label = (i: number) => cats[i] || String(i + 1);
  const stacked = grouping !== 'clustered' && kind !== 'scatter';
  // Stacked totals per category, split into positive and negative parts as Excel stacks them.
  const sums = (i: number) => {
    let pos = 0;
    let neg = 0;
    for (const s of series) {
      const v = s.vals[i] ?? 0;
      if (v >= 0) pos += v;
      else neg += v;
    }
    return { pos, neg };
  };
  const value = (si: number, i: number) => {
    const v = series[si].vals[i] ?? 0;
    if (grouping !== 'percent') return v;
    const { pos, neg } = sums(i);
    const t = pos - neg;
    return t ? v / t : 0;
  };
  let lo = 0;
  let hi = 0;
  for (let i = 0; i < n; i++) {
    if (stacked) {
      let pos = 0;
      let neg = 0;
      for (let si = 0; si < series.length; si++) {
        const v = value(si, i);
        if (v >= 0) pos += v;
        else neg += v;
      }
      hi = Math.max(hi, pos);
      lo = Math.min(lo, neg);
    } else for (const s of series) for (const v of [s.vals[i]]) if (v !== null && v !== undefined) ((hi = Math.max(hi, v)), (lo = Math.min(lo, v)));
  }
  const yt = grouping === 'percent' && stacked ? [0, 0.2, 0.4, 0.6, 0.8, 1] : niceTicks(lo, hi);
  const [y0, y1] = [yt[0], yt[yt.length - 1]];
  // Scatter: x values are numbers on a second value axis.
  let xt: number[] = [];
  if (kind === 'scatter') {
    const xs = series.flatMap((s) => s.vals.map((_, i) => s.xs[i] ?? i + 1));
    xt = niceTicks(Math.min(0, ...xs), Math.max(...xs, 1));
  }
  let out = '';
  // Room for tick labels and axis titles.
  const valW = Math.max(...yt.map((v) => tickText(v, percent && stacked).length)) * 6 + 8;
  const catTitle = o.cat_title ?? null;
  const valTitle = o.val_title ?? null;
  let area = { ...p };
  const leftTitle = horizontal ? catTitle : valTitle;
  const bottomTitle = horizontal ? valTitle : catTitle;
  if (leftTitle) {
    out += text(p.x + 8, p.y + p.h / 2, fit(leftTitle, p.h), { rotate: true, size: 11 });
    area = { ...area, x: area.x + 16, w: area.w - 16 };
  }
  if (bottomTitle) {
    out += text(area.x + area.w / 2, p.y + p.h - 2, fit(bottomTitle, area.w), { size: 11 });
    area = { ...area, h: area.h - 16 };
  }
  const leftW = horizontal ? Math.min(area.w / 3, Math.max(...Array.from({ length: n }, (_, i) => label(i).length)) * 6 + 8) : valW;
  const plot = { x: area.x + leftW, y: area.y + 4, w: Math.max(10, area.w - leftW - 6), h: Math.max(10, area.h - 22) };
  const vPos = (v: number) => (horizontal ? plot.x + ((v - y0) / (y1 - y0 || 1)) * plot.w : plot.y + plot.h - ((v - y0) / (y1 - y0 || 1)) * plot.h);
  // Gridlines and value labels.
  for (const v of yt) {
    const at = vPos(v);
    if (horizontal) {
      out += `<line x1="${at.toFixed(1)}" y1="${plot.y}" x2="${at.toFixed(1)}" y2="${plot.y + plot.h}" stroke="${GRID}"/>`;
      out += text(at, plot.y + plot.h + 14, tickText(v, percent && stacked), { size: 10 });
    } else {
      out += `<line x1="${plot.x}" y1="${at.toFixed(1)}" x2="${plot.x + plot.w}" y2="${at.toFixed(1)}" stroke="${GRID}"/>`;
      out += text(plot.x - 4, at + 3.5, tickText(v, percent && stacked), { size: 10, anchor: 'end' });
    }
  }
  if (kind === 'scatter') {
    const [x0, x1] = [xt[0], xt[xt.length - 1]];
    const xPos = (v: number) => plot.x + ((v - x0) / (x1 - x0 || 1)) * plot.w;
    for (const v of xt) out += text(xPos(v), plot.y + plot.h + 14, tickText(v, false), { size: 10 });
    out += `<line x1="${plot.x}" y1="${plot.y + plot.h}" x2="${plot.x + plot.w}" y2="${plot.y + plot.h}" stroke="${GRID}"/>`;
    series.forEach((s, si) => {
      s.vals.forEach((v, i) => {
        if (v === null) return;
        out += `<circle cx="${xPos(s.xs[i] ?? i + 1).toFixed(1)}" cy="${vPos(v).toFixed(1)}" r="3.5" fill="${PALETTE[si % PALETTE.length]}"/>`;
      });
    });
    return out;
  }
  // Category slots along the other axis.
  const slots = Math.max(1, n);
  const span = horizontal ? plot.h : plot.w;
  const slot = span / slots;
  const baseline = vPos(Math.max(y0, Math.min(0, y1)));
  const catLine = horizontal
    ? `<line x1="${baseline.toFixed(1)}" y1="${plot.y}" x2="${baseline.toFixed(1)}" y2="${plot.y + plot.h}" stroke="#BFBFBF"/>`
    : `<line x1="${plot.x}" y1="${baseline.toFixed(1)}" x2="${plot.x + plot.w}" y2="${baseline.toFixed(1)}" stroke="#BFBFBF"/>`;
  const every = Math.max(1, Math.ceil((n * (horizontal ? 14 : 36)) / span));
  for (let i = 0; i < n; i += every) {
    // Horizontal bars list the first category at the bottom, as Excel does.
    const mid = horizontal ? plot.y + plot.h - (i + 0.5) * slot : plot.x + (i + 0.5) * slot;
    out += horizontal ? text(plot.x - 4, mid + 3.5, fit(label(i), leftW - 6), { size: 10, anchor: 'end' }) : text(mid, plot.y + plot.h + 14, fit(label(i), slot * every - 2), { size: 10 });
  }
  if (kind === 'column' || kind === 'bar') {
    // Excel's default gap: 219% of a bar between clusters, bars touching within one.
    const gap = grouping === 'clustered' ? 2.19 : 1.5;
    const groups = grouping === 'clustered' ? series.length : 1;
    const bw = slot / (groups + gap);
    for (let i = 0; i < n; i++) {
      let pos = 0;
      let neg = 0;
      series.forEach((s, si) => {
        const v = value(si, i);
        if (s.vals[i] === null || s.vals[i] === undefined) return;
        let a: number;
        let b: number;
        if (grouping === 'clustered') [a, b] = [0, v];
        else if (v >= 0) [a, b] = [pos, (pos += v)];
        else [a, b] = [neg, (neg += v)];
        const k = grouping === 'clustered' ? si : 0;
        const start = (horizontal ? plot.y + plot.h - (i + 1) * slot : plot.x + i * slot) + (gap / 2) * bw + k * bw;
        const [pa, pb] = [vPos(a), vPos(b)];
        const color = PALETTE[si % PALETTE.length];
        out += horizontal
          ? `<rect x="${Math.min(pa, pb).toFixed(1)}" y="${start.toFixed(1)}" width="${Math.abs(pb - pa).toFixed(1)}" height="${bw.toFixed(1)}" fill="${color}"/>`
          : `<rect x="${start.toFixed(1)}" y="${Math.min(pa, pb).toFixed(1)}" width="${bw.toFixed(1)}" height="${Math.abs(pb - pa).toFixed(1)}" fill="${color}"/>`;
      });
    }
    return out + catLine;
  }
  // Lines and areas: points at the middle of each category (areas span edge to edge, as Excel draws them).
  const x = (i: number) => (kind === 'area' ? plot.x + (n > 1 ? (i / (n - 1)) * plot.w : plot.w / 2) : plot.x + (i + 0.5) * slot);
  const under = new Array(n).fill(0);
  const layers: string[] = [];
  series.forEach((s, si) => {
    const color = PALETTE[si % PALETTE.length];
    const tops = Array.from({ length: n }, (_, i) => (stacked ? under[i] + value(si, i) : value(si, i)));
    if (kind === 'area') {
      const base = stacked ? [...under] : new Array(n).fill(0);
      const pts = tops.map((v, i) => `${x(i).toFixed(1)},${vPos(v).toFixed(1)}`);
      const back = base.map((v, i) => `${x(i).toFixed(1)},${vPos(v).toFixed(1)}`).reverse();
      layers.push(`<polygon points="${[...pts, ...back].join(' ')}" fill="${color}"${stacked ? '' : ' fill-opacity="0.85"'}/>`);
    } else {
      // Gaps break the line, as Excel's "show empty cells as gaps".
      let d = '';
      let pen = false;
      tops.forEach((v, i) => {
        if (s.vals[i] === null || s.vals[i] === undefined) return void (pen = false);
        d += `${pen ? 'L' : 'M'}${x(i).toFixed(1)},${vPos(v).toFixed(1)}`;
        pen = true;
      });
      layers.push(`<path d="${d}" fill="none" stroke="${color}" stroke-width="2.25" stroke-linejoin="round" stroke-linecap="round"/>`);
      if (o.markers) tops.forEach((v, i) => s.vals[i] !== null && s.vals[i] !== undefined && layers.push(`<circle cx="${x(i).toFixed(1)}" cy="${vPos(v).toFixed(1)}" r="3" fill="${color}"/>`));
    }
    if (stacked) tops.forEach((v, i) => (under[i] = v));
  });
  return out + layers.join('') + catLine;
}

// ---- Kinds as the panel offers them ---------------------------------------------------------

/** Chart types as Excel's gallery names them, with what they set. */
export const KINDS: { id: string; label: string; kind: ChartKind; grouping: Grouping; markers: boolean }[] = [
  { id: 'column', label: 'Clustered column', kind: 'column', grouping: 'clustered', markers: false },
  { id: 'column-stacked', label: 'Stacked column', kind: 'column', grouping: 'stacked', markers: false },
  { id: 'column-percent', label: '100% stacked column', kind: 'column', grouping: 'percent', markers: false },
  { id: 'bar', label: 'Clustered bar', kind: 'bar', grouping: 'clustered', markers: false },
  { id: 'bar-stacked', label: 'Stacked bar', kind: 'bar', grouping: 'stacked', markers: false },
  { id: 'bar-percent', label: '100% stacked bar', kind: 'bar', grouping: 'percent', markers: false },
  { id: 'line', label: 'Line', kind: 'line', grouping: 'clustered', markers: false },
  { id: 'line-markers', label: 'Line with markers', kind: 'line', grouping: 'clustered', markers: true },
  { id: 'pie', label: 'Pie', kind: 'pie', grouping: 'clustered', markers: false },
  { id: 'doughnut', label: 'Doughnut', kind: 'doughnut', grouping: 'clustered', markers: false },
  { id: 'scatter', label: 'Scatter', kind: 'scatter', grouping: 'clustered', markers: false },
  { id: 'area', label: 'Area', kind: 'area', grouping: 'clustered', markers: false },
  { id: 'area-stacked', label: 'Stacked area', kind: 'area', grouping: 'stacked', markers: false },
  { id: 'area-percent', label: '100% stacked area', kind: 'area', grouping: 'percent', markers: false },
];

export const kindId = (o: ChartObject) =>
  KINDS.find((k) => k.kind === o.kind && (k.kind === 'line' ? k.markers === !!o.markers : k.grouping === (o.grouping ?? 'clustered')))?.id ??
  KINDS.find((k) => k.kind === o.kind)?.id ??
  'column';

/** The object as `add_chart` takes it (without the live view). */
export function definition(o: ChartObject): ChartObject {
  const { view: _view, ...def } = o;
  return def;
}

/** Operations that turn chart `now` (or nothing) into `want` (or nothing): for undo and redo. */
export function opsBetween(sheet: number, now: ChartObject | null, want: ChartObject | null): Op[] {
  if (!want) return now ? [op({ op: 'delete_chart', sheet, id: now.id })] : [];
  if (!now) return [op({ op: 'add_chart', sheet, chart: definition(want) })];
  const out: Op[] = [];
  if (JSON.stringify(now.anchor) !== JSON.stringify(want.anchor)) out.push(op({ op: 'move_chart', sheet, id: want.id, anchor: want.anchor }));
  if (want.opaque === undefined) {
    const props = { kind: want.kind, grouping: want.grouping, markers: want.markers, title: want.title ?? null, auto_title: want.auto_title, legend: want.legend ?? null, cat_title: want.cat_title ?? null, val_title: want.val_title ?? null, series: want.series };
    out.push(op({ op: 'set_chart', sheet, id: want.id, props }));
  }
  return out;
}

// ---- The layer over the grid ----------------------------------------------------------------

/** What the layer needs from the grid. */
export interface Host {
  geo: Geo;
  sheet(): number;
  charts(sheet: number): ChartObject[];
  /** Apply operations as one edit; false if the engine refused them. */
  commit(ops: Op[]): boolean;
  /** Record an undo step: the chart before and after. */
  record(sheet: number, before: ChartObject | null, after: ChartObject | null): void;
  focusGrid(): void;
}

const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const;
type Handle = (typeof HANDLES)[number] | 'move';

export class ChartLayer {
  selected: string | null = null;
  private list: ChartObject[] = [];
  private drag: { id: string; handle: Handle; x: number; y: number; box: Box; el: HTMLElement; moved: boolean } | null = null;

  constructor(
    private host: Host,
    private layer: HTMLElement,
    private panel: HTMLElement,
  ) {
    layer.addEventListener('pointerdown', (e) => this.down(e));
    layer.addEventListener('pointermove', (e) => this.moveTo(e));
    layer.addEventListener('pointerup', (e) => this.up(e));
    layer.addEventListener('pointercancel', () => this.cancel());
    panel.addEventListener('change', (e) => this.panelChange(e));
    panel.addEventListener('keydown', (e) => {
      // Enter in the title field takes it; Escape gives up and returns to the grid.
      if (e.key === 'Enter') (e.target as HTMLElement).blur();
      if (e.key === 'Escape') {
        this.syncPanel();
        host.focusGrid();
      }
      e.stopPropagation();
    });
    panel.addEventListener('click', (e) => {
      if ((e.target as HTMLElement).closest('[data-act="delete"]')) this.deleteSelected();
    });
  }

  /** Reread the active sheet's charts and redraw them (after any edit, a sheet switch or a layout change). */
  refresh() {
    this.list = this.host.charts(this.host.sheet());
    if (this.selected && !this.list.some((c) => c.id === this.selected)) this.selected = null;
    this.draw();
  }

  get(id: string | null): ChartObject | null {
    return this.list.find((c) => c.id === id) ?? null;
  }

  draw() {
    const g = this.host.geo;
    this.layer.innerHTML = this.list
      .map((o) => {
        const b = anchorBox(o.anchor, g);
        const w = Math.max(1, Math.round(b.w));
        const h = Math.max(1, Math.round(b.h));
        const on = o.id === this.selected;
        const handles = on ? HANDLES.map((k) => `<i class="ch-h ch-${k}" data-h="${k}"></i>`).join('') : '';
        return `<div class="chart${on ? ' on' : ''}" data-id="${xesc(o.id)}" style="left:${b.x}px;top:${b.y}px;width:${w}px;height:${h}px">${chartSvg(o, w, h)}${handles}</div>`;
      })
      .join('');
    this.syncPanel();
  }

  select(id: string | null) {
    if (this.selected === id) return;
    this.selected = id;
    this.draw();
  }

  /** Keys while a chart is selected: Delete removes it, Escape returns to the cells. True if handled. */
  key(e: KeyboardEvent): boolean {
    if (!this.selected) return false;
    if (e.key === 'Delete' || e.key === 'Backspace') {
      this.deleteSelected();
      return true;
    }
    if (e.key === 'Escape') {
      this.select(null);
      return true;
    }
    // Arrows nudge the chart a pixel (with Shift, ten), as in Excel.
    const step = e.shiftKey ? 10 : 1;
    const d = ({ ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, -step], ArrowDown: [0, step] } as Record<string, [number, number]>)[e.key];
    if (d && !e.metaKey && !e.ctrlKey) {
      const o = this.get(this.selected);
      if (o && o.opaque === undefined) {
        const b = anchorBox(o.anchor, this.host.geo);
        this.place(o, { ...b, x: Math.max(0, b.x + d[0]), y: Math.max(0, b.y + d[1]) });
      }
      return true;
    }
    // Anything else (typing) goes back to the cells.
    this.select(null);
    return false;
  }

  deleteSelected() {
    const o = this.get(this.selected);
    if (!o) return;
    const sheet = this.host.sheet();
    if (this.host.commit([op({ op: 'delete_chart', sheet, id: o.id })])) this.host.record(sheet, o, null);
    this.selected = null;
    this.refresh();
    this.host.focusGrid();
  }

  /** Add a chart, select it and record the step. */
  add(chart: ChartObject) {
    const sheet = this.host.sheet();
    if (!this.host.commit([op({ op: 'add_chart', sheet, chart: definition(chart) })])) return;
    this.selected = chart.id;
    this.refresh();
    this.host.record(sheet, null, this.get(chart.id));
  }

  private change(o: ChartObject, ops: Op[]) {
    const sheet = this.host.sheet();
    if (!this.host.commit(ops)) return this.refresh();
    this.refresh();
    this.host.record(sheet, o, this.get(o.id));
  }

  private place(o: ChartObject, b: Box) {
    const anchor = boxAnchor(b, o.anchor, this.host.geo);
    if (JSON.stringify(anchor) === JSON.stringify(o.anchor)) return this.draw();
    this.change(o, [op({ op: 'move_chart', sheet: this.host.sheet(), id: o.id, anchor })]);
  }

  private down(e: PointerEvent) {
    const el = (e.target as HTMLElement).closest<HTMLElement>('.chart');
    if (!el || e.button !== 0) return;
    // The grid underneath mustn't start a selection.
    e.stopPropagation();
    e.preventDefault();
    const id = el.dataset.id ?? null;
    this.select(id);
    this.host.focusGrid();
    const o = this.get(id);
    // Objects xlsx-base keeps but doesn't draw stay where the file put them.
    if (!o || o.opaque !== undefined) return;
    const fresh = this.layer.querySelector<HTMLElement>(`.chart[data-id="${CSS.escape(o.id)}"]`)!;
    const handle = ((e.target as HTMLElement).dataset.h as Handle | undefined) ?? 'move';
    this.drag = { id: o.id, handle, x: e.clientX, y: e.clientY, box: anchorBox(o.anchor, this.host.geo), el: fresh, moved: false };
    this.layer.setPointerCapture(e.pointerId);
  }

  /** Where the dragged chart is now: moved, or resized from the handle held. */
  private dragged(e: PointerEvent): Box {
    const d = this.drag!;
    const dx = e.clientX - d.x;
    const dy = e.clientY - d.y;
    const b = { ...d.box };
    const h = d.handle;
    if (h === 'move') return { ...b, x: Math.max(0, b.x + dx), y: Math.max(0, b.y + dy) };
    const MIN = 24;
    if (h.includes('e')) b.w = Math.max(MIN, b.w + dx);
    if (h.includes('s')) b.h = Math.max(MIN, b.h + dy);
    if (h.includes('w')) {
      const w = Math.max(MIN, b.w - dx);
      b.x = Math.max(0, b.x + b.w - w);
      b.w = w;
    }
    if (h.includes('n')) {
      const hh = Math.max(MIN, b.h - dy);
      b.y = Math.max(0, b.y + b.h - hh);
      b.h = hh;
    }
    return b;
  }

  private moveTo(e: PointerEvent) {
    const d = this.drag;
    if (!d) return;
    if (Math.hypot(e.clientX - d.x, e.clientY - d.y) > 2) d.moved = true;
    if (!d.moved) return;
    const b = this.dragged(e);
    Object.assign(d.el.style, { left: `${b.x}px`, top: `${b.y}px`, width: `${b.w}px`, height: `${b.h}px` });
    // While resizing, redraw at the new size so labels stay readable.
    if (d.handle !== 'move') {
      const o = this.get(d.id);
      const svg = d.el.querySelector('svg');
      if (o && svg) svg.outerHTML = chartSvg(o, Math.round(b.w), Math.round(b.h));
    }
  }

  private up(e: PointerEvent) {
    const d = this.drag;
    if (!d) return;
    const box = this.dragged(e);
    this.drag = null;
    const o = this.get(d.id);
    if (o && d.moved) this.place(o, box);
  }

  private cancel() {
    this.drag = null;
    this.draw();
  }

  // ---- The panel

  private syncPanel() {
    const o = this.get(this.selected);
    const editable = !!o && o.opaque === undefined;
    this.panel.hidden = !o;
    if (!o) return;
    const field = <T extends HTMLElement>(name: string) => this.panel.querySelector<T>(`[name="${name}"]`)!;
    for (const el of this.panel.querySelectorAll<HTMLInputElement | HTMLSelectElement>('select, input')) el.disabled = !editable;
    field<HTMLElement>('label').textContent = editable ? '' : `${o.opaque ?? 'Object'}: kept as it is in the file`;
    if (!editable) return;
    field<HTMLSelectElement>('kind').value = kindId(o);
    const title = field<HTMLInputElement>('title');
    if (document.activeElement !== title) title.value = o.title ?? o.view?.title ?? '';
    field<HTMLSelectElement>('legend').value = o.legend ?? '';
    const axes = o.kind !== 'pie' && o.kind !== 'doughnut';
    for (const name of ['cat_title', 'val_title']) {
      const f = field<HTMLInputElement>(name);
      f.disabled = !axes;
      if (document.activeElement !== f) f.value = (name === 'cat_title' ? o.cat_title : o.val_title) ?? '';
    }
  }

  private panelChange(e: Event) {
    const o = this.get(this.selected);
    if (!o || o.opaque !== undefined) return;
    const t = e.target as HTMLInputElement | HTMLSelectElement;
    const sheet = this.host.sheet();
    let props: Record<string, unknown> = {};
    if (t.name === 'kind') {
      const k = KINDS.find((x) => x.id === t.value);
      if (!k) return;
      props = { kind: k.kind, grouping: k.grouping, markers: k.markers };
    } else if (t.name === 'title') {
      const v = t.value.trim();
      // Clearing the title removes it, rather than letting Excel's automatic title come back.
      props = v ? { title: v, auto_title: true } : { title: null, auto_title: false };
    } else if (t.name === 'legend') props = { legend: t.value || null };
    else if (t.name === 'cat_title' || t.name === 'val_title') props = { [t.name]: t.value.trim() || null };
    else return;
    this.change(o, [op({ op: 'set_chart', sheet, id: o.id, props })]);
  }
}
