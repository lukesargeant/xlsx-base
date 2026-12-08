// Pivot tables in the grid: Insert PivotTable, the field list beside the
// sheet when a pivot's cell is selected, filter dropdowns, undo steps.
// Every change is an operation through the host's `commit` (create_pivot,
// set_pivot, refresh_pivot, delete_pivot); the engine computes the cells.

import './pivot.css';
import type { Engine, SheetList } from './engine';
import { op, type Op } from './ops';
import {
  SUMMARIES,
  ZONES,
  displayOrder,
  filterText,
  moveEntry,
  placeField,
  setSummary,
  showItems,
  tickField,
  untickField,
  zonesOf,
  type Area,
  type PivotModel,
  type Summary,
  type Zone,
} from './pivotModel';

type Rect = { r0: number; c0: number; r1: number; c1: number };

/** What the grid lends the pivot code. */
export interface PivotHost {
  engine: Engine;
  commit(ops: Op[]): Op[] | null;
  active(): number;
  selection(): Rect;
  cursor(): { r: number; c: number };
  sheets(): SheetList;
  addSheet(): number | null;
  showSheet(id: number): void;
  select(r: number, c: number): void;
  status(text: string, isError?: boolean): void;
  record(step: PivotStep): void;
  /** A cell's box in the scrolling sheet's coordinates (for filter buttons). */
  cellBox(r: number, c: number): { x: number; y: number; w: number; h: number };
  sizer: HTMLElement;
  /** Redraw, save and update tabs after a change. */
  changed(): void;
}

/**
 * An undo step: the pivot's model before and after (null where it didn't
 * exist), and cells a new pivot was laid over, to put back if it's undone.
 */
export type PivotStep = { pivot: true; s: number; before: PivotModel | null; after: PivotModel | null; covered: [number, number, string][] };

const colName = (c: number) => {
  let s = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const colIndex = (letters: string) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
const esc = (s: string) => s.replace(/[&<>"]/g, (ch) => `&${({ '&': 'amp', '<': 'lt', '>': 'gt', '"': 'quot' })[ch]};`);
const quoteSheet = (name: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);
const areaText = ([r0, c0, r1, c1]: Area) => `$${colName(c0)}$${r0 + 1}:$${colName(c1)}$${r1 + 1}`;
const inside = (a: Area, r: number, c: number) => r >= a[0] && r <= a[2] && c >= a[1] && c <= a[3];

/** A reference such as `Sheet1!$A$1:$D$20`, `'Q1 Sales'!A1:D9` or `H3`: [sheet name or null, area]. */
export function parseRef(text: string): [string | null, Area] | null {
  const m = /^\s*(?:(?:'((?:[^']|'')+)'|([^!'\s]+))!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?\s*$/.exec(text);
  if (!m) return null;
  const sheet = m[1]?.replace(/''/g, "'") ?? m[2] ?? null;
  const [c0, r0] = [colIndex(m[3]), Number(m[4]) - 1];
  const [c1, r1] = m[5] ? [colIndex(m[5]), Number(m[6]) - 1] : [c0, r0];
  if (r0 < 0 || r1 < 0) return null;
  return [sheet, [Math.min(r0, r1), Math.min(c0, c1), Math.max(r0, r1), Math.max(c0, c1)]];
}

export class Pivots {
  private panel = document.createElement('aside');
  private popup = document.createElement('div');
  private dialog = document.createElement('div');
  private decor = document.createElement('div');
  /** The pivot the panel shows (sheet, name), and what it last drew. */
  private open: { s: number; name: string } | null = null;
  private drawnKey = '';
  private labelCache = new Map<string, string[][]>();
  private drag: { zone: Zone | 'list'; index: number; field: number } | null = null;

  constructor(private h: PivotHost) {
    this.panel.id = 'pivot-panel';
    this.panel.hidden = true;
    this.popup.id = 'pivot-popup';
    this.popup.hidden = true;
    this.dialog.id = 'pivot-dialog';
    this.dialog.hidden = true;
    this.decor.className = 'pivot-decor';
    document.body.append(this.panel, this.popup, this.dialog);
    h.sizer.append(this.decor);
    // The toolbar's Insert PivotTable button.
    // The ribbon's Insert tab, as in Excel (or the toolbar, if there's no ribbon).
    const tools = document.querySelector('#tools [data-tab="insert"]') ?? document.getElementById('tools');
    if (tools) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.id = 'insert-pivot';
      btn.title = 'Insert PivotTable';
      btn.setAttribute('aria-label', 'Insert PivotTable');
      btn.innerHTML = `<svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true"><path d="M2 2h12v12H2zM2 6h12M6 2v12" fill="none" stroke="currentColor" stroke-width="1.3"/><path d="M9 9h3m-1.5-1.5v3" stroke="currentColor" stroke-width="1.3"/></svg><span>PivotTable</span>`;
      btn.addEventListener('click', () => this.insertDialog());
      tools.append(btn);
    }
    document.addEventListener('pointerdown', (e) => {
      if (!this.popup.hidden && !this.popup.contains(e.target as Node) && !(e.target as HTMLElement).closest('.pivot-drop')) this.closePopup();
    });
    this.wirePanel();
  }

  // ---- Reading ------------------------------------------------------------

  private list: PivotModel[] | null = null;

  private all(): PivotModel[] {
    return (this.list ??= this.h.engine.pivots());
  }

  /** Forget what was read: the workbook changed. */
  invalidate() {
    this.list = null;
  }

  private find(s: number, name: string): PivotModel | undefined {
    return this.all().find((p) => p.sheet === s && p.name.toLowerCase() === name.toLowerCase());
  }

  /** The pivot covering a cell. */
  at(s: number, r: number, c: number): PivotModel | undefined {
    return this.all().find((p) => p.sheet === s && (inside(p.table, r, c) || (p.filters !== null && inside(p.filters, r, c))));
  }

  private labels(p: PivotModel): string[][] {
    const key = JSON.stringify([p.sheet, p.name, p.fields.map((f) => f.items)]);
    let l = this.labelCache.get(key);
    if (!l) {
      l = this.h.engine.pivotLabels(p.sheet, p.name);
      this.labelCache.clear();
      this.labelCache.set(key, l);
    }
    return l;
  }

  /**
   * Excel refuses inserting or deleting rows or columns that cut through a
   * pivot ("can't make this change … because it will affect a PivotTable").
   * Lines wholly before it just move it.
   */
  blocksLines(s: number, axis: 'rows' | 'cols', at: number, count: number, insert: boolean): boolean {
    return this.all().some((p) => {
      if (p.sheet !== s) return false;
      return [p.table, ...(p.filters ? [p.filters] : [])].some((a) => {
        const [lo, hi] = axis === 'rows' ? [a[0], a[2]] : [a[1], a[3]];
        return insert ? at > lo && at <= hi : at <= hi && at + count - 1 >= lo;
      });
    });
  }

  // ---- Changing ------------------------------------------------------------

  /** Replace a pivot's model (recomputed by the engine), recording undo. */
  private set(before: PivotModel, after: PivotModel): boolean {
    const done = this.h.commit([op({ op: 'set_pivot', pivot: after })]);
    if (!done) return false;
    const now = this.find(after.sheet, after.name) ?? after;
    this.h.record({ pivot: true, s: after.sheet, before, after: now, covered: [] });
    this.h.changed();
    this.update(true);
    return true;
  }

  private refresh(p: PivotModel) {
    if (!this.h.commit([op({ op: 'refresh_pivot', sheet: p.sheet, name: p.name })])) return;
    const now = this.find(p.sheet, p.name);
    if (now) this.h.record({ pivot: true, s: p.sheet, before: p, after: now, covered: [] });
    this.h.status('PivotTable refreshed');
    this.h.changed();
    this.update(true);
  }

  private remove(p: PivotModel) {
    if (!this.h.commit([op({ op: 'delete_pivot', sheet: p.sheet, name: p.name })])) return;
    this.h.record({ pivot: true, s: p.sheet, before: p, after: null, covered: [] });
    this.h.changed();
    this.update(true);
  }

  /** Undo (back) or redo a step. */
  undo(step: PivotStep, back: boolean) {
    const [from, to] = back ? [step.after, step.before] : [step.before, step.after];
    const ops: Op[] = [];
    if (from && !to) ops.push(op({ op: 'delete_pivot', sheet: from.sheet, name: from.name }));
    else if (to && !from) ops.push(op({ op: 'create_pivot', pivot: to }));
    else if (to) ops.push(op({ op: 'set_pivot', pivot: to }));
    // Undoing a new pivot puts back what it was laid over.
    if (back && !step.before && step.covered.length) ops.push(op({ op: 'set_cells', sheet: step.s, cells: step.covered, infer: false }));
    if (!back && !step.before && step.covered.length) ops.unshift(op({ op: 'set_cells', sheet: step.s, cells: step.covered.map(([r, c]) => [r, c, '']), infer: false }));
    if (step.s !== this.h.active()) this.h.showSheet(step.s);
    this.h.commit(ops);
    this.h.changed();
    this.update(true);
  }

  // ---- Insert PivotTable ------------------------------------------------------

  insertDialog() {
    const s = this.h.active();
    const sel = this.h.selection();
    // One cell proposes the data around it, as Excel does.
    const area: Area = sel.r0 === sel.r1 && sel.c0 === sel.c1 ? this.h.engine.currentRegion(s, sel.r0, sel.c0) : [sel.r0, sel.c0, sel.r1, sel.c1];
    const sheetName = this.h.sheets().find(([id]) => id === s)?.[1] ?? '';
    this.dialog.innerHTML = `
      <form class="pivot-form" role="dialog" aria-label="Create PivotTable">
        <h2>Create PivotTable</h2>
        <label>Table/Range <input name="source" value="${esc(`${quoteSheet(sheetName)}!${areaText(area)}`)}" spellcheck="false" autocomplete="off"></label>
        <fieldset><legend>Place it</legend>
          <label class="row"><input type="radio" name="where" value="new" checked> New worksheet</label>
          <label class="row"><input type="radio" name="where" value="here"> Existing worksheet</label>
          <input name="dest" placeholder="${esc(quoteSheet(sheetName))}!H3" spellcheck="false" autocomplete="off" disabled>
        </fieldset>
        <p class="pivot-error" role="alert"></p>
        <div class="buttons"><button type="button" data-act="cancel">Cancel</button><button type="submit" class="primary">OK</button></div>
      </form>`;
    this.dialog.hidden = false;
    const form = this.dialog.querySelector('form')!;
    const dest = form.elements.namedItem('dest') as HTMLInputElement;
    const err = form.querySelector('.pivot-error')!;
    form.addEventListener('change', () => {
      dest.disabled = (form.elements.namedItem('where') as RadioNodeList).value !== 'here';
      if (!dest.disabled && !dest.value) dest.focus();
    });
    form.querySelector('[data-act="cancel"]')!.addEventListener('click', () => (this.dialog.hidden = true));
    form.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') this.dialog.hidden = true;
    });
    form.addEventListener('submit', (e) => {
      e.preventDefault();
      const problem = this.create(
        (form.elements.namedItem('source') as HTMLInputElement).value,
        dest.disabled ? null : dest.value,
      );
      if (problem) err.textContent = problem;
      else this.dialog.hidden = true;
    });
    (form.elements.namedItem('source') as HTMLInputElement).select();
  }

  private sheetId(name: string | null, fallback: number): number | undefined {
    if (name === null) return fallback;
    return this.h.sheets().find(([, n]) => n.toLowerCase() === name.toLowerCase())?.[0];
  }

  /** Make a pivot from the dialog's answers; returns a problem to show, or null. */
  create(sourceText: string, destText: string | null): string | null {
    const src = parseRef(sourceText);
    if (!src) return 'The source reference isn’t valid.';
    const srcSheet = this.sheetId(src[0], this.h.active());
    if (srcSheet === undefined) return `There’s no sheet called ${src[0]}.`;
    if (src[1][2] === src[1][0]) return 'The source needs a heading row and at least one row of data.';
    let sheet: number;
    let at: [number, number];
    if (destText === null) {
      const id = this.h.addSheet();
      if (id === null) return 'Couldn’t add a sheet.';
      sheet = id;
      at = [2, 0];
    } else {
      const d = parseRef(destText);
      if (!d) return 'The destination reference isn’t valid.';
      const id = this.sheetId(d[0], this.h.active());
      if (id === undefined) return `There’s no sheet called ${d[0]}.`;
      sheet = id;
      at = [d[1][0], d[1][1]];
    }
    const made = this.h.engine.newPivot(sheet, at[0], at[1], srcSheet, src[1]);
    if (!made.ok) return made.error;
    // What's there now, to warn about and to put back on undo.
    const before = new Map<string, string>();
    for (const [r, c, input] of this.h.engine.sheetCells(sheet)) if (input) before.set(`${r},${c}`, input);
    if (!this.h.commit([op({ op: 'create_pivot', pivot: made.pivot })])) return 'Couldn’t make the PivotTable.';
    const p = this.find(sheet, made.pivot.name)!;
    const areas = [p.table, ...(p.filters ? [p.filters] : [])];
    const covered: [number, number, string][] = [];
    for (const [k, input] of before) {
      const [r, c] = k.split(',').map(Number);
      if (areas.some((a) => inside(a, r, c))) covered.push([r, c, input]);
    }
    if (covered.length && !confirm('There’s already data in the cells the PivotTable needs. Replace it?')) {
      this.h.commit([op({ op: 'delete_pivot', sheet, name: p.name }), op({ op: 'set_cells', sheet, cells: covered, infer: false })]);
      this.h.changed();
      return 'The PivotTable wasn’t made.';
    }
    this.h.record({ pivot: true, s: sheet, before: null, after: p, covered });
    if (sheet !== this.h.active()) this.h.showSheet(sheet);
    this.h.select(p.at[0], p.at[1]);
    this.h.changed();
    this.update(true);
    return null;
  }

  // ---- The field list -----------------------------------------------------------

  /** Show or hide the field list for the active cell, and redraw filter buttons. */
  update(force = false) {
    const s = this.h.active();
    const { r, c } = this.h.cursor();
    const p = this.at(s, r, c);
    this.decorate();
    if (!p) {
      if (!this.panel.hidden) {
        this.panel.hidden = true;
        document.body.classList.remove('pivot-open');
        this.closePopup();
      }
      this.open = null;
      this.drawnKey = '';
      return;
    }
    this.open = { s: p.sheet, name: p.name };
    const key = JSON.stringify(p);
    if (!force && key === this.drawnKey && !this.panel.hidden) return;
    this.drawnKey = key;
    this.panel.hidden = false;
    document.body.classList.add('pivot-open');
    // Below the bars, so the status line (where refusals show) stays in sight.
    const top = document.getElementById('sheet')?.getBoundingClientRect().top ?? 0;
    this.panel.style.top = innerWidth > 700 ? `${top}px` : "";
    this.drawPanel(p);
  }

  private current(): PivotModel | undefined {
    return this.open ? this.find(this.open.s, this.open.name) : undefined;
  }

  private drawPanel(p: PivotModel) {
    if (!p.editable) {
      this.panel.innerHTML = `<header><h2>PivotTable Fields</h2><span class="pivot-name">${esc(p.name)}</span></header>
        <p class="pivot-note">This PivotTable uses features xlsx-base doesn’t have yet (such as calculated fields, grouping or “show values as”), so it’s kept exactly as the file has it. It can’t be changed or refreshed here.</p>
        <footer><button type="button" data-act="delete" class="danger">Delete PivotTable</button></footer>`;
      return;
    }
    const fields = p.fields
      .map((f, i) => {
        const on = zonesOf(p, i).length > 0;
        const filtered = f.hidden.length > 0;
        return `<li draggable="true" data-field="${i}"><label><input type="checkbox" data-tick="${i}"${on ? ' checked' : ''}> ${esc(f.name)}</label>${filtered ? '<span class="pivot-filtered" title="Filtered">⧩</span>' : ''}<button type="button" class="pivot-drop" data-filter="${i}" title="Filter and sort ${esc(f.name)}" aria-label="Filter and sort ${esc(f.name)}">▾</button></li>`;
      })
      .join('');
    const zone = (z: Zone, title: string) => {
      const entries =
        z === 'values'
          ? p.values.map((v, i) => [i, v.name, v.field] as const)
          : p[z].map((f, i) => [i, p.fields[f].name, f] as const);
      const chips = entries
        .map(
          ([i, name, f]) =>
            `<li draggable="true" data-zone="${z}" data-index="${i}" data-field="${f}"><span class="pivot-chip-name">${esc(name)}</span>` +
            `<button type="button" data-up="${z}:${i}" title="Move up" aria-label="Move ${esc(name)} up"${i === 0 ? ' disabled' : ''}>↑</button>` +
            `<button type="button" data-down="${z}:${i}" title="Move down" aria-label="Move ${esc(name)} down"${i === entries.length - 1 ? ' disabled' : ''}>↓</button>` +
            `<button type="button" class="pivot-drop" data-chip="${z}:${i}" title="More" aria-label="More for ${esc(name)}">▾</button></li>`,
        )
        .join('');
      return `<section class="pivot-zone" data-drop="${z}"><h3>${title}</h3><ul>${chips || '<li class="pivot-empty">Drag fields here</li>'}</ul></section>`;
    };
    this.panel.innerHTML = `
      <header><h2>PivotTable Fields</h2><span class="pivot-name">${esc(p.name)}</span><button type="button" data-act="close" aria-label="Close field list" title="Close">×</button></header>
      <p class="pivot-hint">Choose fields to add to the report:</p>
      <ul class="pivot-fields">${fields}</ul>
      <div class="pivot-zones">${ZONES.map(([z, t]) => zone(z, t)).join('')}</div>
      <div class="pivot-opts">
        <label>Layout <select data-opt="layout"><option value="compact"${p.layout === 'compact' ? ' selected' : ''}>Compact</option><option value="tabular"${p.layout === 'tabular' ? ' selected' : ''}>Tabular</option></select></label>
        <label class="row"><input type="checkbox" data-opt="subtotals"${p.subtotals ? ' checked' : ''}> Subtotals</label>
        <label class="row"><input type="checkbox" data-opt="grand_row"${p.grand_row ? ' checked' : ''}> Grand total row</label>
        <label class="row"><input type="checkbox" data-opt="grand_col"${p.grand_col ? ' checked' : ''}> Grand total column</label>
      </div>
      <footer><button type="button" data-act="refresh" class="primary">Refresh</button><button type="button" data-act="delete" class="danger">Delete</button></footer>`;
  }

  private wirePanel() {
    const panel = this.panel;
    panel.addEventListener('keydown', (e) => e.stopPropagation());
    panel.addEventListener('click', (e) => {
      const t = e.target as HTMLElement;
      const p = this.current();
      if (!p) return;
      const act = t.closest<HTMLElement>('[data-act]')?.dataset.act;
      if (act === 'refresh') return this.refresh(p);
      if (act === 'delete') return this.remove(p);
      if (act === 'close') {
        panel.hidden = true;
        document.body.classList.remove('pivot-open');
        return;
      }
      const btn = t.closest<HTMLElement>('button');
      if (!btn) return;
      if (btn.dataset.up || btn.dataset.down) {
        const [z, i] = (btn.dataset.up ?? btn.dataset.down)!.split(':');
        const index = Number(i);
        this.set(p, moveEntry(p, z as Zone, index, z as Zone, btn.dataset.up ? index - 1 : index + 1));
      } else if (btn.dataset.filter) {
        this.filterPopup(p, Number(btn.dataset.filter), btn);
      } else if (btn.dataset.chip) {
        const [z, i] = btn.dataset.chip.split(':');
        this.chipMenu(p, z as Zone, Number(i), btn);
      }
    });
    panel.addEventListener('change', (e) => {
      const t = e.target as HTMLInputElement | HTMLSelectElement;
      const p = this.current();
      if (!p) return;
      if (t.dataset.tick) {
        const f = Number(t.dataset.tick);
        this.set(p, (t as HTMLInputElement).checked ? tickField(p, f) : untickField(p, f));
      } else if (t.dataset.opt === 'layout') {
        this.set(p, { ...p, layout: t.value as PivotModel['layout'] });
      } else if (t.dataset.opt) {
        this.set(p, { ...p, [t.dataset.opt]: (t as HTMLInputElement).checked });
      }
    });
    // Dragging fields from the list into an area, and between areas.
    panel.addEventListener('dragstart', (e) => {
      const li = (e.target as HTMLElement).closest<HTMLElement>('li[draggable]');
      if (!li) return;
      const zone = (li.dataset.zone as Zone | undefined) ?? 'list';
      this.drag = { zone, index: Number(li.dataset.index ?? -1), field: Number(li.dataset.field) };
      e.dataTransfer?.setData('text/plain', li.textContent ?? '');
      if (e.dataTransfer) e.dataTransfer.effectAllowed = 'move';
    });
    panel.addEventListener('dragover', (e) => {
      const z = (e.target as HTMLElement).closest<HTMLElement>('[data-drop]');
      if (!z || !this.drag) return;
      e.preventDefault();
      panel.querySelectorAll('.pivot-zone.over').forEach((el) => el.classList.remove('over'));
      z.classList.add('over');
    });
    panel.addEventListener('dragend', () => {
      this.drag = null;
      panel.querySelectorAll('.pivot-zone.over').forEach((el) => el.classList.remove('over'));
    });
    panel.addEventListener('drop', (e) => {
      const zEl = (e.target as HTMLElement).closest<HTMLElement>('[data-drop]');
      const p = this.current();
      const d = this.drag;
      this.drag = null;
      if (!zEl || !p || !d) return;
      e.preventDefault();
      const to = zEl.dataset.drop as Zone;
      // Dropped on an entry: go before it; elsewhere in the area: at the end.
      const onto = (e.target as HTMLElement).closest<HTMLElement>('li[data-index]');
      const at = onto && onto.dataset.zone === to ? Number(onto.dataset.index) : Infinity;
      this.set(p, d.zone === 'list' ? placeField(p, d.field, to, at) : moveEntry(p, d.zone, d.index, to, at === Infinity ? 1e9 : at));
    });
  }

  // ---- Popups -------------------------------------------------------------------------

  private place(anchor: HTMLElement) {
    const r = anchor.getBoundingClientRect();
    this.popup.hidden = false;
    const w = this.popup.offsetWidth;
    this.popup.style.left = `${Math.max(8, Math.min(r.left, innerWidth - w - 8))}px`;
    this.popup.style.top = `${Math.min(r.bottom + 4, innerHeight - this.popup.offsetHeight - 8)}px`;
  }

  private closePopup() {
    this.popup.hidden = true;
    this.popup.innerHTML = '';
  }

  /** Move a chip to another area, remove it, or (values) change its summary and name. */
  private chipMenu(p: PivotModel, zone: Zone, index: number, anchor: HTMLElement) {
    const moves = ZONES.filter(([z]) => z !== zone)
      .map(([z, t]) => `<button type="button" data-to="${z}">Move to ${t}</button>`)
      .join('');
    const v = zone === 'values' ? p.values[index] : null;
    const settings = v
      ? `<hr><label>Summarize by <select data-summary>${SUMMARIES.map(([s, t]) => `<option value="${s}"${s === v.summary ? ' selected' : ''}>${t}</option>`).join('')}</select></label>
         <label>Custom name <input data-caption value="${esc(v.name)}" spellcheck="false"></label>
         <p class="pivot-error" role="alert"></p>
         <button type="button" data-apply class="primary">OK</button>`
      : '';
    this.popup.innerHTML = `<div class="pivot-menu">${moves}<button type="button" data-remove class="danger">Remove field</button>${settings}</div>`;
    this.place(anchor);
    const pop = this.popup;
    pop.onkeydown = (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') this.closePopup();
      if (e.key === 'Enter' && v) (pop.querySelector('[data-apply]') as HTMLButtonElement).click();
    };
    pop.onclick = (e) => {
      const b = (e.target as HTMLElement).closest('button');
      if (!b) return;
      if (b.dataset.to) {
        this.closePopup();
        this.set(p, moveEntry(p, zone, index, b.dataset.to as Zone, 1e9));
      } else if (b.hasAttribute('data-remove')) {
        this.closePopup();
        if (zone === 'values') this.set(p, { ...p, values: p.values.filter((_, i) => i !== index) });
        else this.set(p, { ...p, [zone]: p[zone].filter((_, i) => i !== index) });
      } else if (b.hasAttribute('data-apply') && v) {
        const summary = (pop.querySelector('[data-summary]') as HTMLSelectElement).value as Summary;
        let q = setSummary(p, index, summary);
        const caption = (pop.querySelector('[data-caption]') as HTMLInputElement).value;
        if (caption !== v.name) q = { ...q, values: q.values.map((x, i) => (i === index ? { ...x, name: caption } : x)) };
        const problem = this.problem(q);
        if (problem) {
          pop.querySelector('.pivot-error')!.textContent = problem;
          return;
        }
        this.closePopup();
        this.set(p, q);
      }
    };
  }

  /** Excel's objection to a value caption, if any. */
  private problem(p: PivotModel): string | null {
    for (const [i, v] of p.values.entries()) {
      if (!v.name.trim()) return 'A value needs a name.';
      const clash = p.fields.some((f) => f.name.toLowerCase() === v.name.toLowerCase()) || p.values.some((w, j) => j !== i && w.name.toLowerCase() === v.name.toLowerCase());
      if (clash) return 'PivotTable field name already exists.';
    }
    return null;
  }

  /** Tick the items to show, and sort, for one field. */
  filterPopup(p: PivotModel, field: number, anchor: HTMLElement) {
    const f = p.fields[field];
    const labels = this.labels(p)[field] ?? [];
    const order = displayOrder(f, labels);
    const items = order
      .map((i) => `<label class="row"><input type="checkbox" data-item="${i}"${f.hidden.includes(i) ? '' : ' checked'}> ${esc(labels[i] ?? '')}</label>`)
      .join('');
    this.popup.innerHTML = `<div class="pivot-filter">
        <div class="pivot-sort"><button type="button" data-sort="ascending"${f.sort === 'ascending' ? ' aria-pressed="true"' : ''}>Sort A to Z</button><button type="button" data-sort="descending"${f.sort === 'descending' ? ' aria-pressed="true"' : ''}>Sort Z to A</button></div>
        <label class="row all"><input type="checkbox" data-all${f.hidden.length ? '' : ' checked'}> (Select All)</label>
        <div class="pivot-items">${items}</div>
        <p class="pivot-error" role="alert"></p>
        <div class="buttons"><button type="button" data-cancel>Cancel</button><button type="button" data-ok class="primary">OK</button></div>
      </div>`;
    this.place(anchor);
    const pop = this.popup;
    const boxes = () => [...pop.querySelectorAll<HTMLInputElement>('[data-item]')];
    pop.onkeydown = (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') this.closePopup();
    };
    pop.onchange = (e) => {
      const t = e.target as HTMLInputElement;
      if (t.hasAttribute('data-all')) for (const b of boxes()) b.checked = t.checked;
      else (pop.querySelector('[data-all]') as HTMLInputElement).checked = boxes().every((b) => b.checked);
    };
    pop.onclick = (e) => {
      const b = (e.target as HTMLElement).closest('button');
      if (!b) return;
      if (b.hasAttribute('data-cancel')) return this.closePopup();
      if (b.dataset.sort) {
        this.closePopup();
        const sort = f.sort === b.dataset.sort ? 'manual' : (b.dataset.sort as 'ascending' | 'descending');
        const q = JSON.parse(JSON.stringify(p)) as PivotModel;
        q.fields[field].sort = sort;
        this.set(p, q);
        return;
      }
      if (b.hasAttribute('data-ok')) {
        const shown = boxes().filter((x) => x.checked).map((x) => Number(x.dataset.item));
        if (!shown.length) {
          pop.querySelector('.pivot-error')!.textContent = 'Select at least one item.';
          return;
        }
        this.closePopup();
        this.set(p, showItems(p, field, shown));
      }
    };
  }

  // ---- Filter buttons on the sheet ---------------------------------------------------------

  /** Dropdown buttons on filter cells and on the row and column label headings, as Excel draws them. */
  decorate() {
    const s = this.h.active();
    let html = '';
    for (const p of this.all()) {
      if (p.sheet !== s || !p.editable) continue;
      const button = (r: number, c: number, field: number, text: string) => {
        const b = this.h.cellBox(r, c);
        if (!b.w || !b.h) return;
        const size = Math.min(17, b.h - 3);
        html += `<button type="button" class="pivot-drop pivot-cellbtn" data-s="${s}" data-name="${esc(p.name)}" data-field="${field}" title="${esc(text)}" aria-label="${esc(text)}" style="left:${b.x + b.w - size - 2}px;top:${b.y + (b.h - size) / 2}px;width:${size}px;height:${size}px">▾</button>`;
      };
      p.pages.forEach((f, i) => p.filters && button(p.filters[0] + i, p.filters[1] + 1, f, `Filter ${p.fields[f]?.name ?? ''}`));
      const compact = p.layout === 'compact';
      const header = p.cols.length ? p.at[0] + p.cols.length + (p.values.length > 1 ? 1 : 0) : p.at[0];
      if (p.rows.length) {
        if (compact) button(header, p.at[1], p.rows[0], `Filter ${p.fields[p.rows[0]].name}`);
        else p.rows.forEach((f, i) => button(header, p.at[1] + i, f, `Filter ${p.fields[f].name}`));
      }
      if (p.cols.length) {
        const c0 = p.at[1] + (p.rows.length ? (compact ? 1 : p.rows.length) : 1);
        if (compact) button(p.at[0], c0, p.cols[0], `Filter ${p.fields[p.cols[0]].name}`);
        else p.cols.forEach((f, i) => button(p.at[0], c0 + i, f, `Filter ${p.fields[f].name}`));
      }
    }
    if (this.decor.innerHTML !== html) this.decor.innerHTML = html;
  }

  /** Clicks on the sheet's filter buttons (the grid hands them over). */
  cellButton(target: HTMLElement): boolean {
    const b = target.closest<HTMLElement>('.pivot-cellbtn');
    if (!b) return false;
    const p = this.find(Number(b.dataset.s), b.dataset.name ?? '');
    if (p) this.filterPopup(p, Number(b.dataset.field), b);
    return true;
  }

  /** The filter cell's text for a field, as the engine would write it (for tests and the panel). */
  filterLabel(p: PivotModel, field: number): string {
    return filterText(p.fields[field], this.labels(p)[field] ?? []);
  }
}
