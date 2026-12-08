// Conditional formatting in the grid: Excel's common presets, drawing what the
// engine says each visible cell looks like (engine/src/cf.rs), clearing rules,
// and a small "manage rules" list. Edits are `set_cond_formats` operations
// carrying the sheet's whole rule list, so undo just puts the old list back.

import './cf.css';
import type { CondFmt, CondLook, CondRule, Engine } from './engine';
import { op, type Op } from './ops';

export type Rect = { r0: number; c0: number; r1: number; c1: number };
/** An undo step: a sheet's rule list before and after. */
export type CondStep = { s: number; cond: [CondRule[], CondRule[]] };

// ---- Ranges ----------------------------------------------------------------------

function colName(c: number): string {
  let s = '';
  for (c += 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s;
  return s;
}

function parseCell(s: string): { r: number; c: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(s.trim());
  if (!m) return null;
  let c = 0;
  for (const ch of m[1].toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64;
  return { r: Number(m[2]) - 1, c: c - 1 };
}

/** `A1:B5 D3` as rectangles (unreadable parts are skipped). */
export function parseSqref(sqref: string): Rect[] {
  const out: Rect[] = [];
  for (const item of sqref.split(/\s+/).filter(Boolean)) {
    const [a, b = a] = item.split(':');
    const p = parseCell(a);
    const q = parseCell(b);
    if (p && q) out.push({ r0: Math.min(p.r, q.r), c0: Math.min(p.c, q.c), r1: Math.max(p.r, q.r), c1: Math.max(p.c, q.c) });
  }
  return out;
}

export function rectText(r: Rect): string {
  const a = `${colName(r.c0)}${r.r0 + 1}`;
  return r.r0 === r.r1 && r.c0 === r.c1 ? a : `${a}:${colName(r.c1)}${r.r1 + 1}`;
}

export const sqrefOf = (rects: Rect[]) => rects.map(rectText).join(' ');

const overlaps = (a: Rect, b: Rect) => a.r0 <= b.r1 && b.r0 <= a.r1 && a.c0 <= b.c1 && b.c0 <= a.c1;

/** What's left of `a` once `cut` is taken out: up to four rectangles (above, below, left, right). */
export function subtract(a: Rect, cut: Rect): Rect[] {
  if (!overlaps(a, cut)) return [a];
  const out: Rect[] = [];
  if (a.r0 < cut.r0) out.push({ ...a, r1: cut.r0 - 1 });
  if (a.r1 > cut.r1) out.push({ ...a, r0: cut.r1 + 1 });
  const r0 = Math.max(a.r0, cut.r0);
  const r1 = Math.min(a.r1, cut.r1);
  if (a.c0 < cut.c0) out.push({ r0, r1, c0: a.c0, c1: cut.c0 - 1 });
  if (a.c1 > cut.c1) out.push({ r0, r1, c0: cut.c1 + 1, c1: a.c1 });
  return out;
}

/**
 * Excel's "Clear rules from selected cells": the selection leaves every
 * rule's ranges, and rules left with nothing go. (A rule's formulas stay
 * written for its old top-left cell; Excel rewrites them for the new one,
 * which only matters for relative formulas when the first cells are cleared.)
 */
export function clearIn(rules: CondRule[], s: Rect): CondRule[] {
  const out: CondRule[] = [];
  for (const rule of rules) {
    const rects = parseSqref(rule.sqref);
    if (!rects.some((r) => overlaps(r, s))) {
      out.push(rule);
      continue;
    }
    const left = rects.flatMap((r) => subtract(r, s));
    if (left.length) out.push({ ...rule, sqref: sqrefOf(left) });
  }
  return out;
}

// ---- Presets ---------------------------------------------------------------------

/** Excel's preset formats for "Highlight cells rules". */
export const STYLES: { id: string; label: string; fmt: CondFmt }[] = [
  { id: 'red', label: 'Light red fill with dark red text', fmt: { fill: '#FFC7CE', color: '#9C0006' } },
  { id: 'yellow', label: 'Yellow fill with dark yellow text', fmt: { fill: '#FFEB9C', color: '#9C5700' } },
  { id: 'green', label: 'Green fill with dark green text', fmt: { fill: '#C6EFCE', color: '#006100' } },
  { id: 'lightred', label: 'Light red fill', fmt: { fill: '#FFC7CE' } },
  { id: 'redtext', label: 'Red text', fmt: { color: '#9C0006' } },
  { id: 'redborder', label: 'Red border', fmt: { bl: 'thin #FF0000', br: 'thin #FF0000', bt: 'thin #FF0000', bb: 'thin #FF0000' } },
];

/**
 * A value typed into a rule's box as the formula the file stores: numbers
 * and references as they are, `=…` without the `=`, anything else as quoted
 * text (as Excel does).
 */
export function valueFormula(v: string): string {
  const t = v.trim();
  if (t.startsWith('=')) return t.slice(1);
  if (t !== '' && !Number.isNaN(Number(t))) return t;
  if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(t)) return t;
  return `"${t.replace(/"/g, '""')}"`;
}

export type Highlight = 'greaterThan' | 'lessThan' | 'between' | 'equal' | 'containsText' | 'duplicateValues';

export function highlightRule(kind: Highlight, sqref: string, values: string[], fmt: CondFmt): CondRule {
  switch (kind) {
    case 'containsText':
      return { sqref, type: 'containsText', text: values[0] ?? '', fmt };
    case 'duplicateValues':
      return { sqref, type: 'duplicateValues', fmt };
    default:
      return { sqref, type: 'cellIs', op: kind, f: values.slice(0, kind === 'between' ? 2 : 1).map(valueFormula), fmt };
  }
}

export function topRule(sqref: string, bottom: boolean, percent: boolean, rank: number, fmt: CondFmt): CondRule {
  return { sqref, type: 'top10', bottom, percent, rank, fmt };
}

/** Excel 2010's solid or gradient data bars, with red negative bars on an axis. */
export function dataBarRule(sqref: string, color: string, gradient = true): CondRule {
  return {
    sqref,
    type: 'dataBar',
    cfvo: [{ t: 'autoMin' }, { t: 'autoMax' }],
    color,
    minLength: 0,
    maxLength: 100,
    gradient,
    border: gradient ? color : undefined,
    negColor: '#FF0000',
    negBorder: gradient ? '#FF0000' : undefined,
    axisColor: '#000000',
    x14: true,
  };
}

export const BAR_COLORS = ['#638EC6', '#63C384', '#FF555A', '#FFB628', '#008AEF', '#D6007B'];

const G = '#63BE7B';
const Y = '#FFEB84';
const R = '#F8696B';
const W = '#FCFCFF';
const B = '#5A8AC6';
/** Excel's colour scale presets, named top (highest values) to bottom as Excel does. */
export const SCALES: { id: string; label: string; colors: string[] }[] = [
  { id: 'gyr', label: 'Green – yellow – red', colors: [R, Y, G] },
  { id: 'ryg', label: 'Red – yellow – green', colors: [G, Y, R] },
  { id: 'gwr', label: 'Green – white – red', colors: [R, W, G] },
  { id: 'rwg', label: 'Red – white – green', colors: [G, W, R] },
  { id: 'bwr', label: 'Blue – white – red', colors: [R, W, B] },
  { id: 'rwb', label: 'Red – white – blue', colors: [B, W, R] },
  { id: 'wr', label: 'White – red', colors: [R, W] },
  { id: 'rw', label: 'Red – white', colors: [W, R] },
  { id: 'gw', label: 'Green – white', colors: [W, G] },
  { id: 'wg', label: 'White – green', colors: [G, W] },
];

export function scaleRule(sqref: string, colors: string[]): CondRule {
  const cfvo = colors.length === 3 ? [{ t: 'min' }, { t: 'percentile', v: '50' }, { t: 'max' }] : [{ t: 'min' }, { t: 'max' }];
  return { sqref, type: 'colorScale', cfvo, colors };
}

export const ICON_SETS = ['3Arrows', '3ArrowsGray', '3TrafficLights1', '3Signs', '3Symbols2', '3Flags', '4Arrows', '4TrafficLights', '4Rating', '5Arrows', '5Rating', '5Quarters'];

export function iconRule(sqref: string, set: string): CondRule {
  const n = Number(set[0]);
  const cfvo = Array.from({ length: n }, (_, i) => ({ t: 'percent', v: String(Math.round((i * 100) / n)) }));
  return { sqref, type: 'iconSet', set, cfvo, reverse: false, showValue: true };
}

const OPS: Record<string, string> = {
  between: 'between',
  notBetween: 'not between',
  equal: '=',
  notEqual: '≠',
  greaterThan: '>',
  lessThan: '<',
  greaterThanOrEqual: '≥',
  lessThanOrEqual: '≤',
};

/** A short description of a rule, as Excel's rule manager lists them. */
export function describe(r: CondRule): string {
  // Constants show as typed; formulas and references with their `=`, as Excel's list does.
  const f = (r.f ?? []).map((x) => (/^-?[\d.]+(e[+-]?\d+)?$/i.test(x) || /^".*"$/.test(x) ? x : `=${x}`));
  switch (r.type) {
    case 'cellIs':
      return r.op === 'between' || r.op === 'notBetween' ? `Cell value ${OPS[r.op as string]} ${f[0]} and ${f[1]}` : `Cell value ${OPS[r.op as string] ?? r.op} ${f[0]}`;
    case 'expression':
      return `Formula: ${f[0] ?? ''}`;
    case 'containsText':
      return `Text contains "${r.text}"`;
    case 'notContainsText':
      return `Text doesn't contain "${r.text}"`;
    case 'beginsWith':
      return `Text begins with "${r.text}"`;
    case 'endsWith':
      return `Text ends with "${r.text}"`;
    case 'containsBlanks':
      return 'Blanks';
    case 'notContainsBlanks':
      return 'No blanks';
    case 'containsErrors':
      return 'Errors';
    case 'notContainsErrors':
      return 'No errors';
    case 'duplicateValues':
      return 'Duplicate values';
    case 'uniqueValues':
      return 'Unique values';
    case 'top10':
      return `${r.bottom ? 'Bottom' : 'Top'} ${r.rank}${r.percent ? '%' : ''}`;
    case 'aboveAverage': {
      const sd = Number(r.stdDev) ? ` by ${r.stdDev} std dev` : '';
      return `${r.below ? 'Below' : 'Above'} average${r.equal ? ' or equal' : ''}${sd}`;
    }
    case 'timePeriod':
      return `Date: ${String(r.period).replace(/([A-Z0-9])/g, ' $1').toLowerCase()}`;
    case 'colorScale':
      return `${(r.colors as string[]).length}-colour scale`;
    case 'dataBar':
      return 'Data bar';
    case 'iconSet':
      return `Icon set ${r.set}`;
    default:
      return 'Other rule (kept from the file)';
  }
}

// ---- Drawing ----------------------------------------------------------------------

/** The grid's cell look (main.ts `Look`), with a rule's format laid over it. */
export function overlay<L extends Record<string, unknown>>(look: L, fmt: CondFmt | undefined): L {
  if (!fmt) return look;
  const out: Record<string, unknown> = { ...look };
  for (const k of ['b', 'i', 'u', 's'] as const) {
    if (fmt[k] === 1) out[k] = 1;
    else if (fmt[k] === 0) delete out[k];
  }
  for (const k of ['color', 'fill', 'bl', 'br', 'bt', 'bb'] as const) if (fmt[k]) out[k] = fmt[k];
  return out as L;
}

/** Today as an Excel date serial, in local time. */
export function todaySerial(now = new Date()): number {
  return Math.floor((now.getTime() - now.getTimezoneOffset() * 60000) / 86400000) + 25569;
}

/** A data bar behind a cell's text: `x`, `y`, `w`, `h` are the cell's box. */
export function barHtml(look: CondLook, x: number, y: number, w: number, h: number): string {
  const b = look.bar;
  if (!b) return '';
  const left = x + 1 + b.from * (w - 2);
  const width = Math.max(0, (b.to - b.from) * (w - 2));
  // Excel's gradient fades the bar to white away from its base.
  const toward = b.neg ? 'to left' : 'to right';
  const bg = b.gradient ? `linear-gradient(${toward},${b.color},${b.color}22)` : b.color;
  const border = b.border ? `;border:1px solid ${b.border}` : '';
  let html = `<div class="cfbar" style="left:${left}px;top:${y + 2}px;width:${width}px;height:${h - 3}px;background:${bg}${border}"></div>`;
  if (b.axis !== undefined) {
    html += `<div class="cfaxis" style="left:${x + 1 + b.axis * (w - 2)}px;top:${y + 1}px;height:${h - 1}px;border-color:${b.axisColor ?? '#000'}"></div>`;
  }
  return html;
}

const RED = '#E0483E';
const YEL = '#F2C230';
const GRN = '#3C9A4E';
const GRY = '#808080';

function arrow(angle: number, color: string): string {
  return `<svg viewBox="0 0 16 16" width="14" height="14"><g transform="rotate(${angle} 8 8)"><path d="M8 2l5 6h-3v6H6V8H3z" fill="${color}"/></g></svg>`;
}
const dot = (color: string) => `<svg viewBox="0 0 16 16" width="14" height="14"><circle cx="8" cy="8" r="6" fill="${color}"/></svg>`;
const glyph = (t: string, color: string) => `<span style="color:${color}">${t}</span>`;
function bars(filled: number, of: number): string {
  let s = '';
  for (let i = 0; i < of; i++) s += `<rect x="${1 + i * 3.6}" y="${12 - (i + 1) * (10 / of)}" width="2.6" height="${(i + 1) * (10 / of) + 2}" fill="${i < filled ? '#3B6FB6' : '#C8C8C8'}"/>`;
  return `<svg viewBox="0 0 16 16" width="14" height="14">${s}</svg>`;
}
/** Excel 2010's stars: empty, half and full. */
function star(i: number): string {
  const d = 'M8 1.5l1.9 4.2 4.6.5-3.4 3.1 1 4.5L8 11.5l-4.1 2.3 1-4.5-3.4-3.1 4.6-.5z';
  const half = i === 1 ? '<clipPath id="cfhalf"><rect x="0" y="0" width="8" height="16"/></clipPath>' : '';
  const fill = i === 0 ? '' : `<path d="${d}" fill="#E8B400"${i === 1 ? ' clip-path="url(#cfhalf)"' : ''}/>`;
  return `<svg viewBox="0 0 16 16" width="14" height="14">${half}${fill}<path d="${d}" fill="none" stroke="#E8B400"/></svg>`;
}

function quarter(i: number): string {
  // A pie filled to i quarters.
  const a = (i / 4) * 2 * Math.PI;
  const [x, y] = [8 + 6 * Math.sin(a), 8 - 6 * Math.cos(a)];
  const fill = i === 0 ? '' : i === 4 ? '<circle cx="8" cy="8" r="6" fill="#555"/>' : `<path d="M8 8V2A6 6 0 ${i > 2 ? 1 : 0} 1 ${x.toFixed(2)} ${y.toFixed(2)}z" fill="#555"/>`;
  return `<svg viewBox="0 0 16 16" width="14" height="14"><circle cx="8" cy="8" r="6" fill="none" stroke="#555"/>${fill}</svg>`;
}

/** An icon from one of Excel's sets, by its index from the lowest. */
export function iconSvg(set: string, i: number): string {
  const n = Number(set[0]) || 3;
  const gray = set.includes('Gray');
  if (set.includes('Arrows')) {
    const angles = n === 3 ? [180, 90, 0] : n === 4 ? [180, 135, 45, 0] : [180, 135, 90, 45, 0];
    const colors = gray ? [GRY, GRY, GRY, GRY, GRY] : n === 3 ? [RED, YEL, GRN] : n === 4 ? [RED, YEL, YEL, GRN] : [RED, YEL, YEL, YEL, GRN];
    return arrow(angles[i] ?? 0, colors[i] ?? GRY);
  }
  if (set === '4RedToBlack') return dot(['#222', '#888', '#F4A0A0', RED][i] ?? GRY);
  if (set.includes('TrafficLights') || set === '3Signs') return dot((n === 4 ? ['#222', RED, YEL, GRN] : [RED, YEL, GRN])[i] ?? GRY);
  if (set.startsWith('3Symbols')) return glyph(['✖', '!', '✔'][i] ?? '', [RED, YEL, GRN][i] ?? GRY);
  if (set === '3Flags') return glyph('⚑', [RED, YEL, GRN][i] ?? GRY);
  if (set === '3Stars') return star(i);
  if (set === '3Triangles') return glyph(['▼', '▬', '▲'][i] ?? '', [RED, YEL, GRN][i] ?? GRY);
  if (set.endsWith('Rating')) return bars(n === 5 ? i : i + 1, 4);
  if (set === '5Quarters') return quarter(i);
  if (set === '5Boxes') return bars(i, 4);
  return '';
}

export function iconHtml(look: CondLook, x: number, y: number, h: number): string {
  if (!look.icon) return '';
  return `<div class="cficon" style="left:${x + 2}px;top:${y + 1}px;height:${h}px">${iconSvg(look.icon[0], look.icon[1])}</div>`;
}

// ---- The menus ---------------------------------------------------------------------

export interface CfHost {
  engine: Engine;
  sheet(): number;
  selection(): Rect;
  /** Apply operations as a local edit (main.ts `commit`); null if they failed. */
  commit(ops: Op[]): Op[] | null;
  record(step: CondStep): void;
  /** Redraw and save after a change. */
  changed(): void;
  status(text: string, error?: boolean): void;
  focus(): void;
}

const escHtml = (s: string) => s.replace(/[&<>"]/g, (ch) => `&${({ '&': 'amp', '<': 'lt', '>': 'gt', '"': 'quot' })[ch]};`);

export class CondFormats {
  private rulesBySheet = new Map<number, CondRule[]>();
  private menu = document.createElement('div');
  private form = document.createElement('div');
  private manager = document.createElement('div');

  constructor(private host: CfHost) {
    for (const [el, id] of [
      [this.menu, 'cfmenu'],
      [this.form, 'cfform'],
      [this.manager, 'cfmanage'],
    ] as const) {
      el.id = id;
      el.className = 'cfpop';
      el.hidden = true;
      document.body.append(el);
    }
    this.menu.setAttribute('role', 'menu');
    this.menu.addEventListener('click', (e) => this.onMenu(e));
    document.addEventListener('pointerdown', (e) => {
      for (const el of [this.menu, this.form, this.manager]) if (!el.hidden && !el.contains(e.target as Node)) el.hidden = true;
    });
    document.addEventListener('keydown', (e) => {
      if (e.key !== 'Escape') return;
      const open = [this.menu, this.form, this.manager].filter((el) => !el.hidden);
      if (open.length) {
        for (const el of open) el.hidden = true;
        host.focus();
      }
    });
  }

  /** Forget cached rule lists (after any operation: inserts and renames move rules too). */
  invalidate() {
    this.rulesBySheet.clear();
  }

  rules(sheet: number): CondRule[] {
    let r = this.rulesBySheet.get(sheet);
    if (!r) {
      r = this.host.engine.condFormats(sheet);
      this.rulesBySheet.set(sheet, r);
    }
    return r;
  }

  /** Looks for the visible block, keyed by `key(r, c)`; empty when the sheet has no rules. */
  looks(sheet: number, r0: number, r1: number, c0: number, c1: number, key: (r: number, c: number) => number): Map<number, CondLook> {
    const out = new Map<number, CondLook>();
    if (r1 < r0 || c1 < c0 || !this.rules(sheet).length) return out;
    for (const [r, c, l] of this.host.engine.condLooks(sheet, r0, c0, r1, c1, todaySerial())) out.set(key(r, c), l);
    return out;
  }

  /** Replace the active sheet's rules as one undoable edit. */
  set(rules: CondRule[], sheet = this.host.sheet(), record = true) {
    const before = this.rules(sheet);
    if (JSON.stringify(before) === JSON.stringify(rules)) return;
    if (!this.host.commit([op({ op: 'set_cond_formats', sheet, rules })])) return;
    if (record) this.host.record({ s: sheet, cond: [before, this.rules(sheet)] });
    this.host.changed();
  }

  /** Add a rule above the others, as Excel does with new rules. */
  private add(rule: CondRule) {
    this.set([rule, ...this.rules(this.host.sheet())]);
  }

  private sqref() {
    return rectText(this.host.selection());
  }

  private place(el: HTMLElement, x: number, y: number) {
    el.hidden = false;
    const box = el.getBoundingClientRect();
    el.style.left = `${Math.max(8, Math.min(x, innerWidth - box.width - 8))}px`;
    el.style.top = `${Math.max(8, Math.min(y, innerHeight - box.height - 8))}px`;
  }

  openMenu(x: number, y: number) {
    const b = (act: string, label: string, extra = '') => `<button type="button" data-act="${act}" ${extra}>${label}</button>`;
    const swatches = (kind: string, items: { id: string; html: string; label: string }[]) =>
      `<div class="cfswatches">${items.map((s) => `<button type="button" data-act="${kind}" data-id="${s.id}" title="${s.label}" aria-label="${s.label}">${s.html}</button>`).join('')}</div>`;
    const scale = (cs: string[]) => `<span class="cfscale" style="background:linear-gradient(to bottom,${[...cs].reverse().join(',')})"></span>`;
    const hasHere = this.rules(this.host.sheet()).some((r) => parseSqref(r.sqref).some((q) => overlaps(q, this.host.selection())));
    this.menu.innerHTML =
      `<div class="cfhead">Highlight cells</div>` +
      b('hl', 'Greater than…', 'data-kind="greaterThan"') +
      b('hl', 'Less than…', 'data-kind="lessThan"') +
      b('hl', 'Between…', 'data-kind="between"') +
      b('hl', 'Equal to…', 'data-kind="equal"') +
      b('hl', 'Text that contains…', 'data-kind="containsText"') +
      b('hl', 'Duplicate values…', 'data-kind="duplicateValues"') +
      `<div class="cfhead">Top and bottom</div>` +
      b('top', 'Top 10 items…', 'data-bottom="0" data-percent="0"') +
      b('top', 'Top 10%…', 'data-bottom="0" data-percent="1"') +
      b('top', 'Bottom 10 items…', 'data-bottom="1" data-percent="0"') +
      b('top', 'Bottom 10%…', 'data-bottom="1" data-percent="1"') +
      `<div class="cfhead">Data bars</div>` +
      swatches('bar', BAR_COLORS.map((c) => ({ id: c, label: `Data bar ${c}`, html: `<span class="cfbarsw" style="background:linear-gradient(to right,${c},${c}22)"></span>` }))) +
      `<div class="cfhead">Colour scales</div>` +
      swatches('scale', SCALES.map((s) => ({ id: s.id, label: s.label, html: scale(s.colors) }))) +
      `<div class="cfhead">Icon sets</div>` +
      swatches('icons', ICON_SETS.map((s) => ({ id: s, label: s, html: Array.from({ length: Number(s[0]) }, (_, i) => iconSvg(s, Number(s[0]) - 1 - i)).join('') }))) +
      '<hr>' +
      (hasHere ? b('clearsel', 'Clear rules from selected cells') : '') +
      (this.rules(this.host.sheet()).length ? b('clearsheet', 'Clear rules from entire sheet', 'class="danger"') + b('manage', 'Manage rules…') : '');
    this.place(this.menu, x, y);
    this.menu.querySelector('button')?.focus();
  }

  private onMenu(e: MouseEvent) {
    const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('button');
    if (!btn) return;
    const { act, kind, id } = btn.dataset;
    const { left, top } = this.menu.getBoundingClientRect();
    this.menu.hidden = true;
    const q = this.sqref();
    switch (act) {
      // The form takes focus; the grid gets it back when the form closes.
      case 'hl':
        this.askHighlight(kind as Highlight, left, top);
        return;
      case 'top':
        this.askTop(btn.dataset.bottom === '1', btn.dataset.percent === '1', left, top);
        return;
      case 'bar':
        this.add(dataBarRule(q, id!));
        break;
      case 'scale':
        this.add(scaleRule(q, SCALES.find((s) => s.id === id)!.colors));
        break;
      case 'icons':
        this.add(iconRule(q, id!));
        break;
      case 'clearsel':
        this.set(clearIn(this.rules(this.host.sheet()), this.host.selection()));
        break;
      case 'clearsheet':
        this.set([]);
        break;
      case 'manage':
        this.openManager(left, top);
        return;
    }
    this.host.focus();
  }

  private styleSelect(selected = 'red') {
    return `<select name="style" aria-label="Format with">${STYLES.map((s) => `<option value="${s.id}"${s.id === selected ? ' selected' : ''}>${s.label}</option>`).join('')}</select>`;
  }

  /** A small form; `done` gets its fields, returning an error to show or nothing. */
  private ask(x: number, y: number, title: string, fields: string, done: (data: FormData) => string | void) {
    this.form.innerHTML = `<form><div class="cfhead">${escHtml(title)}</div>${fields}<div class="cfrow cfend"><button type="button" data-act="cancel">Cancel</button><button type="submit" class="primary">OK</button></div><div class="cferr" role="alert"></div></form>`;
    const f = this.form.querySelector('form')!;
    f.addEventListener('submit', (e) => {
      e.preventDefault();
      const err = done(new FormData(f));
      if (err) this.form.querySelector('.cferr')!.textContent = err;
      else {
        this.form.hidden = true;
        this.host.focus();
      }
    });
    f.querySelector('[data-act=cancel]')!.addEventListener('click', () => {
      this.form.hidden = true;
      this.host.focus();
    });
    this.place(this.form, x, y);
    f.querySelector<HTMLInputElement>('input, select')?.focus();
    f.querySelector<HTMLInputElement>('input')?.select();
  }

  private askHighlight(kind: Highlight, x: number, y: number) {
    const titles: Record<Highlight, string> = {
      greaterThan: 'Format cells that are greater than',
      lessThan: 'Format cells that are less than',
      between: 'Format cells that are between',
      equal: 'Format cells that are equal to',
      containsText: 'Format cells that contain the text',
      duplicateValues: 'Format cells that contain',
    };
    const input = (name: string, label: string) => `<input name="${name}" aria-label="${label}" autocomplete="off" spellcheck="false">`;
    const fields =
      kind === 'duplicateValues'
        ? `<div class="cfrow"><select name="dup" aria-label="Which values"><option value="duplicateValues">Duplicate</option><option value="uniqueValues">Unique</option></select> values with</div>`
        : kind === 'between'
          ? `<div class="cfrow">${input('a', 'From')} and ${input('b', 'To')}</div><div class="cfrow">with</div>`
          : `<div class="cfrow">${input('a', 'Value')} with</div>`;
    this.ask(x, y, titles[kind], fields + `<div class="cfrow">${this.styleSelect()}</div>`, (d) => {
      const fmt = STYLES.find((s) => s.id === d.get('style'))!.fmt;
      const a = String(d.get('a') ?? '').trim();
      const b = String(d.get('b') ?? '').trim();
      if (kind !== 'duplicateValues' && !a) return 'Enter a value';
      if (kind === 'between' && !b) return 'Enter both values';
      const rule = highlightRule(kind, this.sqref(), [a, b], fmt);
      if (kind === 'duplicateValues') rule.type = String(d.get('dup'));
      this.add(rule);
    });
  }

  private askTop(bottom: boolean, percent: boolean, x: number, y: number) {
    const title = `Format cells that rank in the ${bottom ? 'bottom' : 'top'}`;
    const fields = `<div class="cfrow"><input name="rank" type="number" min="1" max="${percent ? 100 : 1000}" value="10" aria-label="How many">${percent ? '%' : ''} with</div><div class="cfrow">${this.styleSelect()}</div>`;
    this.ask(x, y, title, fields, (d) => {
      const rank = Number(d.get('rank'));
      if (!Number.isInteger(rank) || rank < 1 || rank > (percent ? 100 : 1000)) return percent ? 'Enter 1 to 100' : 'Enter 1 to 1000';
      this.add(topRule(this.sqref(), bottom, percent, rank, STYLES.find((s) => s.id === d.get('style'))!.fmt));
    });
  }

  /** The sheet's rules, highest priority first: change where each applies, reorder, delete. */
  openManager(x: number, y: number) {
    const sheet = this.host.sheet();
    const draw = () => {
      const rules = this.rules(sheet);
      const swatch = (r: CondRule) => {
        const f = r.fmt;
        if (r.type === 'colorScale') return `<span class="cfsw" style="background:linear-gradient(to right,${(r.colors as string[]).join(',')})"></span>`;
        if (r.type === 'dataBar') return `<span class="cfsw" style="background:linear-gradient(to right,${r.color},#fff)"></span>`;
        if (r.type === 'iconSet') return `<span class="cfsw cficons">${iconSvg(String(r.set), Number(String(r.set)[0]) - 1)}</span>`;
        return `<span class="cfsw" style="background:${f?.fill ?? 'transparent'};color:${f?.color ?? 'inherit'};font-weight:${f?.b ? 700 : 400}">Ab</span>`;
      };
      this.manager.innerHTML =
        `<div class="cfhead">Conditional formatting rules on this sheet</div>` +
        (rules.length
          ? `<ol class="cfrules">${rules
              .map(
                (r, i) =>
                  `<li data-i="${i}">${swatch(r)}<span class="cfdesc">${escHtml(describe(r))}</span>` +
                  `<input class="cfq" value="${escHtml(r.sqref)}" aria-label="Applies to" spellcheck="false">` +
                  `<label class="cfstop" title="Stop if true"><input type="checkbox" ${r.stop ? 'checked' : ''} aria-label="Stop if true">stop</label>` +
                  `<button type="button" data-act="up" aria-label="Move up" ${i === 0 ? 'disabled' : ''}>↑</button>` +
                  `<button type="button" data-act="down" aria-label="Move down" ${i === rules.length - 1 ? 'disabled' : ''}>↓</button>` +
                  `<button type="button" data-act="del" class="danger" aria-label="Delete rule">✕</button></li>`,
              )
              .join('')}</ol>`
          : '<p class="cfnone">No rules.</p>') +
        `<div class="cfrow cfend"><button type="button" data-act="close" class="primary">Done</button></div><div class="cferr" role="alert"></div>`;
    };
    draw();
    const err = (t: string) => (this.manager.querySelector('.cferr')!.textContent = t);
    this.manager.onclick = (e) => {
      const btn = (e.target as HTMLElement).closest<HTMLButtonElement>('button');
      if (!btn) return;
      if (btn.dataset.act === 'close') {
        this.manager.hidden = true;
        this.host.focus();
        return;
      }
      const i = Number(btn.closest<HTMLElement>('li')?.dataset.i);
      const rules = [...this.rules(sheet)];
      if (btn.dataset.act === 'del') rules.splice(i, 1);
      else {
        const j = btn.dataset.act === 'up' ? i - 1 : i + 1;
        [rules[i], rules[j]] = [rules[j], rules[i]];
      }
      this.set(rules, sheet);
      draw();
    };
    this.manager.onchange = (e) => {
      const t = e.target as HTMLInputElement;
      const i = Number(t.closest<HTMLElement>('li')?.dataset.i);
      const rules = [...this.rules(sheet)];
      if (t.type === 'checkbox') rules[i] = { ...rules[i], stop: t.checked };
      else {
        const rects = parseSqref(t.value.replace(/[,;]/g, ' '));
        if (!rects.length) {
          err(`"${t.value}" isn't a range such as A1:B10`);
          return;
        }
        rules[i] = { ...rules[i], sqref: sqrefOf(rects) };
      }
      this.set(rules, sheet);
      draw();
    };
    this.place(this.manager, x, y);
  }
}
