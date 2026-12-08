// Data validation in the grid: the dropdown arrow and its list, input
// messages, the alerts for rejected entries, the Data validation dialog, and
// "Circle invalid data". The rules themselves live in the engine
// (engine/src/validation.rs); this module talks to it through Engine.call and
// to the grid through the small `Grid` interface main.ts provides.

import './validation.css';
import type { Engine } from './engine';
import { op, type Op } from './ops';

/** A rule as the engine writes it (see `rule_json` in validation.rs). */
export interface Rule {
  sqref: string;
  type: Kind;
  operator: string;
  formula1: string;
  formula2: string;
  errorStyle: Style;
  allowBlank: boolean;
  dropdown: boolean;
  showInputMessage: boolean;
  showErrorMessage: boolean;
  errorTitle: string;
  error: string;
  promptTitle: string;
  prompt: string;
  /** Attributes xlsx-base doesn't model, kept as the file wrote them. */
  extra?: string;
  /** Read from Excel 2010's extension list (written back there). */
  ext?: boolean;
}
export type Kind = 'none' | 'whole' | 'decimal' | 'list' | 'date' | 'time' | 'textLength' | 'custom';
export type Style = 'stop' | 'warning' | 'information';
export interface Alert {
  style: Style;
  title: string;
  message: string;
}
/** The alert's answer: put the entry in, edit it again, or drop it. */
export type Verdict = 'accept' | 'retry' | 'cancel';

/** [first row, first col, last row, last col], zero-based. */
export type Area = [number, number, number, number];

// ---- Areas (pure; unit-tested) --------------------------------------------------

export function colName(c: number): string {
  let s = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

function cellRef(ref: string): [number, number] | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref);
  if (!m) return null;
  let c = 0;
  for (const ch of m[1].toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64;
  const r = Number(m[2]);
  return r >= 1 ? [r - 1, c - 1] : null;
}

/** `A1:B3 D5` → areas, corners ordered; null if any item isn't a cell or area. */
export function parseSqref(s: string): Area[] | null {
  const out: Area[] = [];
  for (const item of s.trim().split(/\s+/).filter(Boolean)) {
    const [a, b = a] = item.split(':');
    const p = cellRef(a);
    const q = cellRef(b);
    if (!p || !q) return null;
    out.push([Math.min(p[0], q[0]), Math.min(p[1], q[1]), Math.max(p[0], q[0]), Math.max(p[1], q[1])]);
  }
  return out;
}

export function sqrefText(areas: Area[]): string {
  return areas
    .map(([r0, c0, r1, c1]) => {
      const a = `${colName(c0)}${r0 + 1}`;
      return r0 === r1 && c0 === c1 ? a : `${a}:${colName(c1)}${r1 + 1}`;
    })
    .join(' ');
}

/** What's left of `a` once `cut` is taken out: up to four bands (above, below, left, right). */
export function subtract(a: Area, cut: Area): Area[] {
  const [r0, c0, r1, c1] = a;
  const [x0, y0, x1, y1] = cut;
  if (x0 > r1 || x1 < r0 || y0 > c1 || y1 < c0) return [a];
  const out: Area[] = [];
  if (x0 > r0) out.push([r0, c0, x0 - 1, c1]);
  if (x1 < r1) out.push([x1 + 1, c0, r1, c1]);
  const top = Math.max(r0, x0);
  const bottom = Math.min(r1, x1);
  if (y0 > c0) out.push([top, c0, bottom, y0 - 1]);
  if (y1 < c1) out.push([top, y1 + 1, bottom, c1]);
  return out;
}

/**
 * The sheet's rules after giving `area` the rule `put` (or none, to clear):
 * other rules give up those cells, and rules left with none go. A rule that
 * covers exactly `area` is replaced where it stands, keeping its place and
 * anything about it the dialog doesn't show.
 */
export function withRuleOn(rules: Rule[], area: Area, put: Rule | null): Rule[] {
  const exact = rules.findIndex((r) => {
    const a = parseSqref(r.sqref);
    return a?.length === 1 && a[0].every((v, i) => v === area[i]);
  });
  const out: Rule[] = [];
  rules.forEach((r, i) => {
    if (i === exact) {
      if (put) out.push({ ...r, ...put, sqref: sqrefText([area]) });
      return;
    }
    const left = (parseSqref(r.sqref) ?? []).flatMap((a) => subtract(a, area));
    if (left.length) out.push({ ...r, sqref: sqrefText(left) });
  });
  if (put && exact < 0) out.push({ ...put, sqref: sqrefText([area]) });
  return out;
}

// ---- The engine's calls -----------------------------------------------------------

/** What the grid needs from main.ts. Boxes are in the coordinates of `layer` (the scrolling sheet). */
export interface Grid {
  engine: Engine;
  layer: HTMLElement;
  sheet(): number;
  /** The active cell (a merged area's top-left). */
  cell(): { r: number; c: number };
  selection(): { r0: number; c0: number; r1: number; c1: number };
  /** The active cell's box as it shows (its whole merged area). */
  box(): { x: number; y: number; w: number; h: number };
  /** An area's box. */
  area(r0: number, c0: number, r1: number, c1: number): { x: number; y: number; w: number; h: number };
  /** Put text into a cell as if typed (undoable). */
  enter(s: number, r: number, c: number, text: string): void;
  /** Apply operations as a local edit (main.ts's `commit`); null if they failed. */
  commit(ops: Op[]): Op[] | null;
  /** A sheet's rules changed through the dialog: record the step for undo, redraw and save. */
  rulesChanged(s: number, before: Rule[], after: Rule[]): void;
  status(text: string, isError?: boolean): void;
  focus(): void;
  /** Redraw the visible cells (circles turned on or off). */
  redraw(): void;
}

type CellInfo = { index: number; prompt: [string, string] | null; list: string[] | true | null } | null;

const KIND_NAMES: [Kind, string][] = [
  ['none', 'Any value'],
  ['whole', 'Whole number'],
  ['decimal', 'Decimal'],
  ['list', 'List'],
  ['date', 'Date'],
  ['time', 'Time'],
  ['textLength', 'Text length'],
  ['custom', 'Custom'],
];
const OPERATOR_NAMES: [string, string][] = [
  ['between', 'between'],
  ['notBetween', 'not between'],
  ['equal', 'equal to'],
  ['notEqual', 'not equal to'],
  ['greaterThan', 'greater than'],
  ['lessThan', 'less than'],
  ['greaterThanOrEqual', 'greater than or equal to'],
  ['lessThanOrEqual', 'less than or equal to'],
];
const STYLE_NAMES: [Style, string][] = [
  ['stop', 'Stop'],
  ['warning', 'Warning'],
  ['information', 'Information'],
];

const esc = (s: string) => s.replace(/[&<>"]/g, (ch) => `&${({ '&': 'amp', '<': 'lt', '>': 'gt', '"': 'quot' })[ch]};`);
const el = <T extends HTMLElement = HTMLElement>(html: string): T => {
  const t = document.createElement('template');
  t.innerHTML = html.trim();
  return t.content.firstElementChild as T;
};

export class Validation {
  private arrow = el<HTMLButtonElement>(
    '<button type="button" class="dv-arrow" tabindex="-1" title="Choose from the list (Alt+↓)" aria-label="Choose from the list" hidden><svg viewBox="0 0 10 10" width="9" height="9" aria-hidden="true"><path d="M1.5 3.5 5 7l3.5-3.5" fill="none" stroke="currentColor" stroke-width="1.5"/></svg></button>',
  );
  private tip = el('<div class="dv-tip" role="tooltip" hidden></div>');
  private list = el('<div class="dv-list" hidden><input class="dv-filter" aria-label="Filter the list" spellcheck="false" autocomplete="off"><div class="dv-items" role="listbox"></div></div>');
  private circleLayer = el('<div class="dv-circles" aria-hidden="true"></div>');
  private info: CellInfo = null;
  private items: string[] = [];
  private shown: number[] = [];
  private pick = 0;
  private circling = false;

  constructor(private g: Grid) {
    g.layer.append(this.circleLayer, this.arrow, this.tip, this.list);
    // The arrow and list are inside the sheet, whose pointerdown selects cells.
    for (const x of [this.arrow, this.list]) x.addEventListener('pointerdown', (e) => e.stopPropagation());
    this.arrow.addEventListener('pointerdown', (e) => e.preventDefault());
    this.arrow.addEventListener('click', () => (this.list.hidden ? this.open() : this.close()));
    const filter = this.list.querySelector<HTMLInputElement>('.dv-filter')!;
    filter.addEventListener('input', () => this.filter(filter.value));
    filter.addEventListener('keydown', (e) => this.listKey(e));
    filter.addEventListener('blur', () => setTimeout(() => this.list.contains(document.activeElement) || this.close(false), 0));
    this.list.querySelector('.dv-items')!.addEventListener('click', (e) => {
      const item = (e.target as HTMLElement).closest<HTMLElement>('[data-i]');
      if (item) this.choose(Number(item.dataset.i));
    });
    document.addEventListener('pointerdown', (e) => {
      if (!this.list.hidden && !this.list.contains(e.target as Node) && e.target !== this.arrow) this.close(false);
    });
    // A toolbar button, after the others.
    // The ribbon's Data tab, as in Excel (or the toolbar, if there's no ribbon).
    const tools = document.querySelector('#tools [data-tab="data"]') ?? document.getElementById('tools');
    if (tools) {
      tools.append(
        el(
          '<button type="button" id="dv-open" title="Data validation" aria-label="Data validation"><svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true"><rect x="2" y="3" width="12" height="10" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="m5 8 2 2 4-4" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/></svg><span>Data validation</span></button>',
        ),
      );
      tools.querySelector('#dv-open')!.addEventListener('click', () => this.dialog());
    }
  }

  private call(name: string, args: number[] = [], text?: string) {
    return this.g.engine.call(name, args, text);
  }

  rules(s: number): Rule[] {
    return JSON.parse(this.call('validation_rules', [s]).out) as Rule[];
  }

  /** Replace a sheet's rules (the dialog, and undo), as an operation others see too. */
  setRules(s: number, rules: Rule[]): boolean {
    const ok = !!this.g.commit([op({ op: 'set_validations', sheet: s, rules })]);
    this.sync();
    return ok;
  }

  /** Everything to save with the sheets; null when there's nothing. */
  state(): object | null {
    const st = JSON.parse(this.call('validation_state').out) as { rules: unknown[]; names: unknown[] };
    return st.rules.length || st.names.length ? st : null;
  }

  restore(state: object | undefined) {
    if (state) this.call('restore_validation_state', [], JSON.stringify(state));
  }

  /**
   * Check what's about to go into a cell. Null if it may (the caller puts it
   * in); otherwise the alert is shown, and the promise says what the person
   * chose. Paste and fill don't come here, as in Excel.
   */
  vet(s: number, r: number, c: number, text: string): Promise<Verdict> | null {
    const out = this.call('validation_check', [s, r, c], text).out;
    if (out === 'null') return null;
    return this.alert(JSON.parse(out) as Alert);
  }

  // ---- Following the selection ------------------------------------------------

  /** After the selection moves or anything changes: the arrow and the input message. */
  sync() {
    const { r, c } = this.g.cell();
    const s = this.g.sheet();
    this.info = JSON.parse(this.call('validation_at', [s, r, c, 0]).out) as CellInfo;
    // As in Excel, the arrow sits beside the active cell only.
    this.arrow.hidden = !this.info?.list;
    const prompt = this.info?.prompt;
    this.tip.hidden = !prompt || !this.list.hidden;
    if (prompt) this.tip.innerHTML = (prompt[0] ? `<b>${esc(prompt[0])}</b>` : '') + (prompt[1] ? `<div>${esc(prompt[1])}</div>` : '');
    if (!this.list.hidden && (this.listAt?.[0] !== s || this.listAt[1] !== r || this.listAt[2] !== c)) this.close(false);
    this.place();
  }

  /** Keep the arrow, message and list beside the active cell. */
  place() {
    const b = this.g.box();
    Object.assign(this.arrow.style, { left: `${b.x + b.w + 1}px`, top: `${b.y + Math.max(0, b.h - 18)}px`, height: `${Math.min(b.h, 18)}px` });
    Object.assign(this.tip.style, { left: `${b.x + Math.min(b.w, 40)}px`, top: `${b.y + b.h + 6}px` });
    Object.assign(this.list.style, { left: `${b.x}px`, top: `${b.y + b.h + 1}px`, minWidth: `${b.w + 18}px` });
  }

  /** Alt+Down opens the list; while it's open its own field takes the keys. Returns whether the key was used. */
  key(e: KeyboardEvent): boolean {
    if (e.altKey && e.key === 'ArrowDown' && this.info?.list) {
      this.open();
      return true;
    }
    return false;
  }

  // ---- The list ----------------------------------------------------------------

  private listAt: [number, number, number] | null = null;

  open() {
    const { r, c } = this.g.cell();
    const s = this.g.sheet();
    const info = JSON.parse(this.call('validation_at', [s, r, c, 1]).out) as CellInfo;
    if (!info || !Array.isArray(info.list)) return;
    this.listAt = [s, r, c];
    this.items = info.list;
    const filter = this.list.querySelector<HTMLInputElement>('.dv-filter')!;
    filter.value = '';
    this.tip.hidden = true;
    this.list.hidden = false;
    // Start on the cell's current value, as Excel does.
    const now = this.g.engine.input(s, r, c).toLowerCase();
    this.filter('', Math.max(0, this.items.findIndex((t) => t.toLowerCase() === now)));
    this.place();
    filter.focus({ preventScroll: true });
  }

  /** Close the list; `refocus` puts the keyboard back on the grid. */
  close(refocus = true) {
    if (this.list.hidden) return;
    this.list.hidden = true;
    this.listAt = null;
    this.tip.hidden = !this.info?.prompt;
    if (refocus) this.g.focus();
  }

  private filter(text: string, start = 0) {
    const t = text.trim().toLowerCase();
    this.shown = this.items.flatMap((item, i) => (!t || item.toLowerCase().includes(t) ? [i] : []));
    this.pick = Math.min(start, Math.max(0, this.shown.length - 1));
    if (t) this.pick = 0;
    this.drawList();
  }

  private drawList() {
    const box = this.list.querySelector<HTMLElement>('.dv-items')!;
    box.innerHTML = this.shown.length
      ? this.shown
          .map((i, n) => `<div role="option" data-i="${i}" class="dv-item${n === this.pick ? ' on' : ''}" aria-selected="${n === this.pick}">${esc(this.items[i]) || '&nbsp;'}</div>`)
          .join('')
      : '<div class="dv-none">No matches</div>';
    box.querySelector<HTMLElement>('.on')?.scrollIntoView({ block: 'nearest' });
  }

  private listKey(e: KeyboardEvent) {
    const n = this.shown.length;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      if (n) this.pick = (this.pick + (e.key === 'ArrowDown' ? 1 : n - 1)) % n;
      this.drawList();
    } else if (e.key === 'PageDown' || e.key === 'PageUp') {
      if (n) this.pick = Math.max(0, Math.min(n - 1, this.pick + (e.key === 'PageDown' ? 8 : -8)));
      this.drawList();
    } else if (e.key === 'Enter' || e.key === 'Tab') {
      if (n) this.choose(this.shown[this.pick]);
      else this.close();
    } else if (e.key === 'Escape') this.close();
    else return;
    e.preventDefault();
    e.stopPropagation();
  }

  private choose(i: number) {
    const at = this.listAt;
    this.close();
    if (!at) return;
    // Picking from the list is an entry like any other (and always one the rule takes).
    this.g.enter(at[0], at[1], at[2], this.items[i] ?? '');
  }

  // ---- Alerts --------------------------------------------------------------------

  /** Excel's alert for a rejected entry: Stop (Retry, Cancel), Warning (Continue? Yes, No, Cancel), Information (OK, Cancel). */
  alert(a: Alert): Promise<Verdict> {
    const buttons: [string, Verdict][] =
      a.style === 'warning'
        ? [['Yes', 'accept'], ['No', 'retry'], ['Cancel', 'cancel']]
        : a.style === 'information'
          ? [['OK', 'accept'], ['Cancel', 'cancel']]
          : [['Retry', 'retry'], ['Cancel', 'cancel']];
    const icon = { stop: '✕', warning: '!', information: 'i' }[a.style];
    const modal = el(
      `<div class="dv-modal"><div class="dv-alert" role="alertdialog" aria-modal="true" aria-labelledby="dv-at" aria-describedby="dv-am">` +
        `<div class="dv-alert-body"><span class="dv-icon ${a.style}" aria-hidden="true">${icon}</span><div>` +
        `<h2 id="dv-at">${esc(a.title || 'xlsx-base')}</h2><p id="dv-am">${esc(a.message)}</p>` +
        (a.style === 'warning' ? '<p>Continue?</p>' : '') +
        `</div></div><div class="dv-buttons">${buttons.map(([t, v], i) => `<button type="button" data-v="${v}"${i === 0 ? ' class="primary"' : ''}>${t}</button>`).join('')}</div></div></div>`,
    );
    document.body.append(modal);
    return new Promise((done) => {
      const finish = (v: Verdict) => {
        modal.remove();
        done(v);
      };
      modal.addEventListener('click', (e) => {
        const b = (e.target as HTMLElement).closest<HTMLButtonElement>('button[data-v]');
        if (b) finish(b.dataset.v as Verdict);
      });
      modal.addEventListener('keydown', (e) => {
        e.stopPropagation();
        if (e.key === 'Escape') finish('cancel');
        else if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
          const bs = [...modal.querySelectorAll<HTMLButtonElement>('button')];
          const i = bs.indexOf(document.activeElement as HTMLButtonElement);
          bs[(i + (e.key === 'ArrowRight' ? 1 : bs.length - 1)) % bs.length].focus();
        } else return;
        e.preventDefault();
      });
      modal.querySelector<HTMLButtonElement>('button')!.focus();
    });
  }

  // ---- Circle invalid data -------------------------------------------------------

  menuHtml(): string {
    return (
      '<hr><button type="button" data-act="dv-dialog">Data validation…</button>' +
      `<button type="button" data-act="dv-circle">${this.circling ? 'Clear validation circles' : 'Circle invalid data'}</button>`
    );
  }

  /** A cell-menu item from `menuHtml`. */
  menu(act: string) {
    if (act === 'dv-dialog') this.dialog();
    else if (act === 'dv-circle') {
      this.circling = !this.circling;
      this.g.redraw();
      this.g.focus();
    }
  }

  get circlesOn() {
    return this.circling;
  }

  /** Draw circles round invalid cells in view (called from the grid's render). */
  drawCircles(r0: number, r1: number, c0: number, c1: number) {
    if (!this.circling) {
      if (this.circleLayer.innerHTML) this.circleLayer.innerHTML = '';
      return;
    }
    const cells = JSON.parse(this.call('validation_invalid', [this.g.sheet(), r0, c0, r1, c1]).out) as [number, number][];
    this.circleLayer.innerHTML = cells
      .map(([r, c]) => {
        const b = this.g.area(r, c, r, c);
        return `<div class="dv-circle" style="left:${b.x - 4}px;top:${b.y - 3}px;width:${b.w + 8}px;height:${b.h + 6}px"></div>`;
      })
      .join('');
  }

  // ---- The Data validation dialog ------------------------------------------------

  /** Excel's Data validation dialog for the selection: settings, input message and error alert. */
  dialog() {
    const s = this.g.sheet();
    const { r, c } = this.g.cell();
    const sel = this.g.selection();
    const area: Area = [sel.r0, sel.c0, sel.r1, sel.c1];
    const before = this.rules(s);
    const info = JSON.parse(this.call('validation_at', [s, r, c, 0]).out) as CellInfo;
    const rule: Rule = info
      ? before[info.index]
      : {
          // Excel's defaults for a new rule.
          sqref: '',
          type: 'none',
          operator: 'between',
          formula1: '',
          formula2: '',
          errorStyle: 'stop',
          allowBlank: true,
          dropdown: true,
          showInputMessage: true,
          showErrorMessage: true,
          errorTitle: '',
          error: '',
          promptTitle: '',
          prompt: '',
        };
    const entry = (kind: string, f: string) => (f ? this.call('validation_entry', [], `${kind}\n${f}`).out : '');
    const opts = (list: [string, string][], v: string) => list.map(([k, t]) => `<option value="${k}"${k === v ? ' selected' : ''}>${t}</option>`).join('');
    const modal = el(
      `<div class="dv-modal"><form class="dv-dialog" role="dialog" aria-modal="true" aria-labelledby="dv-title">` +
        `<h2 id="dv-title">Data validation <span class="dv-where">${esc(sqrefText([area]))}</span></h2>` +
        `<fieldset><legend>Settings</legend>` +
        `<label>Allow <select name="type">${opts(KIND_NAMES, rule.type)}</select></label>` +
        `<label class="dv-check"><input type="checkbox" name="allowBlank"${rule.allowBlank ? ' checked' : ''}> Ignore blank</label>` +
        `<label data-for="op">Data <select name="operator">${opts(OPERATOR_NAMES, rule.operator)}</select></label>` +
        `<label data-for="f1"><span class="dv-f1">Minimum</span> <input name="f1" value="${esc(entry(rule.type, rule.formula1))}" spellcheck="false" autocomplete="off"></label>` +
        `<label data-for="f2"><span class="dv-f2">Maximum</span> <input name="f2" value="${esc(entry(rule.type, rule.formula2))}" spellcheck="false" autocomplete="off"></label>` +
        `<label class="dv-check" data-for="list"><input type="checkbox" name="dropdown"${rule.dropdown ? ' checked' : ''}> In-cell dropdown</label>` +
        `</fieldset>` +
        `<fieldset><legend>Input message</legend>` +
        `<label class="dv-check"><input type="checkbox" name="showInputMessage"${rule.showInputMessage ? ' checked' : ''}> Show input message when the cell is selected</label>` +
        `<label>Title <input name="promptTitle" value="${esc(rule.promptTitle)}" maxlength="32"></label>` +
        `<label>Message <textarea name="prompt" rows="2" maxlength="255">${esc(rule.prompt)}</textarea></label>` +
        `</fieldset>` +
        `<fieldset><legend>Error alert</legend>` +
        `<label class="dv-check"><input type="checkbox" name="showErrorMessage"${rule.showErrorMessage ? ' checked' : ''}> Show error alert after invalid data is entered</label>` +
        `<label>Style <select name="errorStyle">${opts(STYLE_NAMES, rule.errorStyle)}</select></label>` +
        `<label>Title <input name="errorTitle" value="${esc(rule.errorTitle)}" maxlength="32"></label>` +
        `<label>Message <textarea name="error" rows="2" maxlength="255">${esc(rule.error)}</textarea></label>` +
        `</fieldset>` +
        `<p class="dv-problem" role="alert"></p>` +
        `<div class="dv-buttons"><button type="button" data-act="clear" class="left">Clear all</button><button type="button" data-act="cancel">Cancel</button><button type="submit" class="primary">OK</button></div>` +
        `</form></div>`,
    );
    const form = modal.querySelector('form')!;
    const field = <T extends HTMLElement = HTMLInputElement>(name: string) => form.elements.namedItem(name) as unknown as T;
    const kindEl = field<HTMLSelectElement>('type');
    const opEl = field<HTMLSelectElement>('operator');
    const problem = form.querySelector<HTMLElement>('.dv-problem')!;
    // Which boxes show, and what they're called, follow the type and operator as in Excel.
    const layout = () => {
      const kind = kindEl.value as Kind;
      const ranged = !['none', 'list', 'custom'].includes(kind);
      const two = ranged && (opEl.value === 'between' || opEl.value === 'notBetween');
      const show = (k: string, on: boolean) => form.querySelectorAll<HTMLElement>(`[data-for="${k}"]`).forEach((x) => (x.hidden = !on));
      show('op', ranged);
      show('f1', kind !== 'none');
      show('f2', two);
      show('list', kind === 'list');
      const noun = kind === 'date' ? 'date' : kind === 'time' ? 'time' : kind === 'textLength' ? 'length' : '';
      const cap = (t: string) => t[0].toUpperCase() + t.slice(1);
      form.querySelector('.dv-f1')!.textContent =
        kind === 'list' ? 'Source' : kind === 'custom' ? 'Formula' : two ? (noun ? `Start ${noun}` : 'Minimum') : noun ? cap(noun) : 'Value';
      form.querySelector('.dv-f2')!.textContent = noun ? `End ${noun}` : 'Maximum';
      field('f1').placeholder = kind === 'list' ? 'Red, Green, Blue  or  =$A$1:$A$9' : kind === 'custom' ? '=ISNUMBER(A1)' : '';
    };
    let shownKind = kindEl.value;
    kindEl.addEventListener('change', () => {
      // A new type starts with empty boxes, as in Excel.
      if (kindEl.value !== shownKind) {
        field('f1').value = '';
        field('f2').value = '';
        shownKind = kindEl.value;
      }
      layout();
    });
    opEl.addEventListener('change', layout);
    layout();

    const close = () => {
      modal.remove();
      this.g.focus();
    };
    const commit = (after: Rule[]) => {
      close();
      if (JSON.stringify(after) === JSON.stringify(before)) return;
      if (this.setRules(s, after)) this.g.rulesChanged(s, before, this.rules(s));
    };
    const formula = (kind: string, text: string): string | null => {
      const res = this.call('validation_formula', [], `${kind}\n${text}`);
      if (res.ret) return res.out;
      problem.textContent = res.out;
      return null;
    };
    form.addEventListener('submit', (e) => {
      e.preventDefault();
      problem.textContent = '';
      const kind = kindEl.value as Kind;
      const ranged = !['none', 'list', 'custom'].includes(kind);
      const two = ranged && (opEl.value === 'between' || opEl.value === 'notBetween');
      const f1 = kind === 'none' ? '' : formula(kind, field('f1').value);
      const f2 = two ? formula(kind, field('f2').value) : '';
      if (f1 === null || f2 === null) return;
      if (kind !== 'none' && !f1) return void (problem.textContent = kind === 'list' ? 'Enter the list’s items or a range' : 'Enter a value');
      if (two && !f2) return void (problem.textContent = 'Enter both values');
      const put: Rule = {
        ...rule,
        type: kind,
        operator: ranged ? opEl.value : 'between',
        formula1: f1,
        formula2: f2,
        allowBlank: field('allowBlank').checked,
        dropdown: kind === 'list' ? field('dropdown').checked : true,
        showInputMessage: field('showInputMessage').checked,
        promptTitle: field('promptTitle').value,
        prompt: field<HTMLTextAreaElement>('prompt').value,
        showErrorMessage: field('showErrorMessage').checked,
        errorStyle: field<HTMLSelectElement>('errorStyle').value as Style,
        errorTitle: field('errorTitle').value,
        error: field<HTMLTextAreaElement>('error').value,
      };
      // "Any value" with no message is no rule at all.
      const keep = kind !== 'none' || (put.showInputMessage && (put.promptTitle || put.prompt));
      commit(withRuleOn(before, area, keep ? put : null));
    });
    form.addEventListener('click', (e) => {
      const act = (e.target as HTMLElement).closest<HTMLButtonElement>('button[data-act]')?.dataset.act;
      if (act === 'cancel') close();
      else if (act === 'clear') commit(withRuleOn(before, area, null));
    });
    modal.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') {
        e.preventDefault();
        close();
      }
    });
    document.body.append(modal);
    (kindEl as HTMLElement).focus();
  }
}
