// Format Cells (⌘1), as Excel's dialog: Number, Alignment, Font, Border and
// Fill tabs. OK changes only what was changed in the dialog, across the
// selection, as Excel does. The number format codes are built as Excel builds
// them, so a file saved from xlsx-base shows the same in Excel (formatCells.test.ts).

export type NumberCategory = 'General' | 'Number' | 'Currency' | 'Accounting' | 'Date' | 'Time' | 'Percentage' | 'Fraction' | 'Scientific' | 'Text' | 'Custom';
/** How negative numbers show: -1234.10, 1234.10 in red, (1234.10), (1234.10) in red. */
export type Negative = 'minus' | 'red' | 'paren' | 'redParen';
export type NumberOpts = { decimals: number; thousands: boolean; negative: Negative; symbol: string; pick: string; custom: string };

export const CATEGORIES: NumberCategory[] = ['General', 'Number', 'Currency', 'Accounting', 'Date', 'Time', 'Percentage', 'Fraction', 'Scientific', 'Text', 'Custom'];
export const SYMBOLS = ['$', '£', '€', '¥', ''];
/** Excel's Date types (m/d/yyyy is built-in 14: the viewer's short date). */
export const DATES = ['m/d/yyyy', 'dddd, mmmm d, yyyy', 'd-mmm-yy', 'd-mmm', 'mmm-yy', 'mmmm d, yyyy', 'd mmm yyyy', 'yyyy-mm-dd', 'm/d/yy h:mm'];
export const TIMES = ['h:mm AM/PM', 'h:mm:ss AM/PM', 'h:mm', 'h:mm:ss', 'mm:ss', '[h]:mm:ss'];
export const FRACTIONS = ['# ?/?', '# ??/??', '# ???/???', '# ?/2', '# ?/4', '# ?/8', '# ??/16', '# ?/10', '# ??/100'];

const zeros = (n: number) => (n > 0 ? '.' + '0'.repeat(n) : '');
/** A symbol as a format writes it: `$` plain, others quoted so they're never read as codes. */
const sym = (s: string) => (s === '' ? '' : s === '$' ? '$' : `"${s}"`);

/** The number format code for a category and its options. */
export function numberCode(cat: NumberCategory, o: NumberOpts): string {
  const d = Math.max(0, Math.min(30, Math.trunc(o.decimals)));
  const negatives = (base: string) => {
    switch (o.negative) {
      case 'red':
        return `${base};[Red]${base}`;
      case 'paren':
        return `${base}_);(${base})`;
      case 'redParen':
        return `${base}_);[Red](${base})`;
      default:
        return base;
    }
  };
  switch (cat) {
    case 'General':
      return 'General';
    case 'Number':
      return negatives(`${o.thousands ? '#,##0' : '0'}${zeros(d)}`);
    case 'Currency':
      return negatives(`${sym(o.symbol)}#,##0${zeros(d)}`);
    case 'Accounting': {
      const n = `#,##0${zeros(d)}`;
      const s = o.symbol ? `${sym(o.symbol)}* ` : '* ';
      return `_(${s}${n}_);_(${s}(${n});_(${s}"-"${'?'.repeat(d)}_);_(@_)`;
    }
    case 'Date':
    case 'Time':
    case 'Fraction':
      return o.pick;
    case 'Percentage':
      return `0${zeros(d)}%`;
    case 'Scientific':
      return `0${zeros(d)}E+00`;
    case 'Text':
      return '@';
    case 'Custom':
      return o.custom.trim() || 'General';
  }
}

/** The category and options that describe a code, so the dialog opens on what the cell has. */
export function readCode(code: string): { cat: NumberCategory; opts: NumberOpts } {
  const c = code || 'General';
  const opts: NumberOpts = { decimals: 2, thousands: false, negative: 'minus', symbol: '$', pick: '', custom: c };
  const decimalsOf = (s: string) => (/\.(0+)/.exec(s)?.[1].length ?? 0);
  const negativeOf = (s: string): Negative => (s.includes('[Red](') ? 'redParen' : s.includes('_);(') ? 'paren' : s.includes(';[Red]') ? 'red' : 'minus');
  if (/^general$/i.test(c)) return { cat: 'General', opts };
  if (c === '@') return { cat: 'Text', opts };
  if (DATES.includes(c)) return { cat: 'Date', opts: { ...opts, pick: c } };
  if (TIMES.includes(c)) return { cat: 'Time', opts: { ...opts, pick: c } };
  if (FRACTIONS.includes(c)) return { cat: 'Fraction', opts: { ...opts, pick: c } };
  for (const d of [0, 1, 2, 3, 4, 5, 6]) {
    const o = { ...opts, decimals: d };
    if (c === numberCode('Percentage', o)) return { cat: 'Percentage', opts: o };
    if (c === numberCode('Scientific', o)) return { cat: 'Scientific', opts: o };
    for (const thousands of [false, true]) {
      for (const negative of ['minus', 'red', 'paren', 'redParen'] as Negative[]) {
        if (c === numberCode('Number', { ...o, thousands, negative })) return { cat: 'Number', opts: { ...o, thousands, negative } };
      }
    }
    for (const symbol of SYMBOLS) {
      for (const negative of ['minus', 'red', 'paren', 'redParen'] as Negative[]) {
        if (c === numberCode('Currency', { ...o, symbol, negative })) return { cat: 'Currency', opts: { ...o, symbol, negative } };
      }
      if (c === numberCode('Accounting', { ...o, symbol })) return { cat: 'Accounting', opts: { ...o, symbol } };
    }
  }
  return { cat: 'Custom', opts: { ...opts, decimals: decimalsOf(c), negative: negativeOf(c) } };
}

// ---- The dialog ------------------------------------------------------------------

/** A cell's look, as main.ts keeps it (the engine's style JSON). */
export type Look = {
  b?: 1;
  i?: 1;
  u?: 1;
  s?: 1;
  wrap?: 1;
  sz?: number;
  font?: string;
  color?: string;
  fill?: string;
  h?: string;
  v?: string;
  bl?: string;
  br?: string;
  bt?: string;
  bb?: string;
};
type Rect = { r0: number; c0: number; r1: number; c1: number };

export interface FormatHost {
  /** The active cell's look and number format. */
  look(): Look;
  format(): string;
  /** The active cell's value shown in `code`. */
  sample(code: string): string;
  /** Whether the selection is (exactly) merged, and whether it's more than one cell. */
  merged(): boolean;
  multi(): boolean;
  /** Apply to every selected cell: a new look from each one's, and a number format if given. */
  apply(edit: ((l: Look, r: number, c: number, s: Rect) => Look) | null, code: string | null): void;
  merge(on: boolean): void;
  focus(): void;
}

const FONTS = ['Aptos Narrow', 'Aptos', 'Calibri', 'Arial', 'Helvetica', 'Times New Roman', 'Georgia', 'Verdana', 'Courier New', 'Cambria'];
const LINES = ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double', 'hair'];
type Edge = 'top' | 'bottom' | 'left' | 'right' | 'inH' | 'inV';

export class FormatCellsDialog {
  private el: HTMLDivElement;
  private host: FormatHost;
  private tab = 'number';

  constructor(host: FormatHost) {
    this.host = host;
    this.el = document.createElement('div');
    this.el.id = 'fmtcells';
    this.el.hidden = true;
    this.el.setAttribute('role', 'dialog');
    this.el.setAttribute('aria-modal', 'true');
    this.el.setAttribute('aria-label', 'Format Cells');
    document.body.append(this.el);
    this.el.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') this.close();
      else if (e.key === 'Enter' && !(e.target instanceof HTMLButtonElement) && !(e.target instanceof HTMLSelectElement)) {
        e.preventDefault();
        this.ok();
      }
    });
  }

  private q<T extends HTMLElement>(sel: string): T {
    return this.el.querySelector<T>(sel)!;
  }

  // What the dialog opened with, to apply only what changed.
  private start = { code: '', look: {} as Look, merged: false };
  private edges = new Map<Edge, string | null>();

  open() {
    const look = this.host.look();
    const code = this.host.format() || 'General';
    this.start = { code, look, merged: this.host.merged() };
    this.edges.clear();
    const { cat, opts } = readCode(code);
    const opt = (v: string, label = v, on = false) => `<option value="${v}"${on ? ' selected' : ''}>${label}</option>`;
    const esc = (v: string) => v.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
    const style = look.b && look.i ? 'bi' : look.b ? 'b' : look.i ? 'i' : '';
    this.el.innerHTML = `
      <div class="fc-box">
        <div class="fc-title">Format Cells</div>
        <div class="fc-tabs" role="tablist">
          ${['number', 'alignment', 'font', 'border', 'fill'].map((t) => `<button type="button" role="tab" data-tab="${t}" aria-selected="${t === this.tab}">${t[0].toUpperCase() + t.slice(1)}</button>`).join('')}
        </div>
        <section data-pane="number">
          <div class="fc-row">
            <select name="cat" size="11" aria-label="Category">${CATEGORIES.map((c) => opt(c, c, c === cat)).join('')}</select>
            <div class="fc-opts">
              <div class="fc-sample">Sample<output name="sample"></output></div>
              <label data-for="Number Currency Accounting Percentage Scientific">Decimal places <input name="dec" type="number" min="0" max="30" value="${opts.decimals}"></label>
              <label data-for="Number"><input name="thou" type="checkbox"${opts.thousands ? ' checked' : ''}> Use 1000 separator (,)</label>
              <label data-for="Currency Accounting">Symbol <select name="sym">${SYMBOLS.map((s) => opt(s, s || 'None', s === opts.symbol)).join('')}</select></label>
              <label data-for="Number Currency">Negative numbers <select name="neg">
                ${opt('minus', '-1,234.10', opts.negative === 'minus')}${opt('red', '1,234.10 in red', opts.negative === 'red')}${opt('paren', '(1,234.10)', opts.negative === 'paren')}${opt('redParen', '(1,234.10) in red', opts.negative === 'redParen')}
              </select></label>
              <label data-for="Date">Type <select name="date">${DATES.map((d) => opt(d, d, d === opts.pick)).join('')}</select></label>
              <label data-for="Time">Type <select name="time">${TIMES.map((d) => opt(d, d, d === opts.pick)).join('')}</select></label>
              <label data-for="Fraction">Type <select name="frac">${FRACTIONS.map((d) => opt(d, d, d === opts.pick)).join('')}</select></label>
              <label data-for="Custom">Type <input name="custom" value="${esc(opts.custom)}" spellcheck="false" autocomplete="off"></label>
              <p class="fc-note" data-for="General">General cells have no specific number format.</p>
              <p class="fc-note" data-for="Text">Text cells show exactly what's typed, even numbers.</p>
            </div>
          </div>
        </section>
        <section data-pane="alignment" hidden>
          <label>Horizontal <select name="h">
            ${opt('', 'General', !look.h)}${['left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'].map((h) => opt(h, { centerContinuous: 'Center Across Selection' }[h] ?? h[0].toUpperCase() + h.slice(1), look.h === h)).join('')}
          </select></label>
          <label>Vertical <select name="v">
            ${opt('', 'Bottom', !look.v)}${['top', 'center', 'justify', 'distributed'].map((v) => opt(v, v[0].toUpperCase() + v.slice(1), look.v === v)).join('')}
          </select></label>
          <label><input name="wrap" type="checkbox"${look.wrap ? ' checked' : ''}> Wrap text</label>
          <label><input name="merge" type="checkbox"${this.start.merged ? ' checked' : ''}${this.host.multi() || this.start.merged ? '' : ' disabled'}> Merge cells</label>
        </section>
        <section data-pane="font" hidden>
          <label>Font <input name="font" list="fc-fonts" value="${esc(look.font ?? '')}" placeholder="(Body font)" spellcheck="false" autocomplete="off"></label>
          <datalist id="fc-fonts">${FONTS.map((f) => `<option value="${f}">`).join('')}</datalist>
          <label>Font style <select name="style">${opt('', 'Regular', style === '')}${opt('i', 'Italic', style === 'i')}${opt('b', 'Bold', style === 'b')}${opt('bi', 'Bold Italic', style === 'bi')}</select></label>
          <label>Size <input name="sz" type="number" min="1" max="409" step="0.5" value="${look.sz ?? ''}" placeholder="11"></label>
          <label>Underline <select name="u">${opt('', 'None', !look.u)}${opt('1', 'Single', !!look.u)}</select></label>
          <label>Color <input name="color" type="color" value="${(look.color ?? '#000000').toLowerCase()}"> <button type="button" data-act="autocolor">Automatic</button></label>
          <label><input name="strike" type="checkbox"${look.s ? ' checked' : ''}> Strikethrough</label>
          <div class="fc-preview" name="preview">AaBbCcYyZz</div>
        </section>
        <section data-pane="border" hidden>
          <div class="fc-row">
            <div class="fc-opts">
              <label>Line <select name="line">${LINES.map((l) => opt(l, l[0].toUpperCase() + l.slice(1), l === 'thin')).join('')}</select></label>
              <label>Color <input name="bcolor" type="color" value="#000000"> <label class="fc-inline"><input name="bauto" type="checkbox" checked> Automatic</label></label>
            </div>
            <div class="fc-opts">
              <div class="fc-presets"><button type="button" data-preset="none">None</button><button type="button" data-preset="outline">Outline</button><button type="button" data-preset="inside">Inside</button></div>
              <div class="fc-edges">
                ${(['top', 'bottom', 'left', 'right', 'inH', 'inV'] as Edge[]).map((e) => `<button type="button" data-edge="${e}" aria-pressed="false">${{ top: 'Top', bottom: 'Bottom', left: 'Left', right: 'Right', inH: 'Inside horizontal', inV: 'Inside vertical' }[e]}</button>`).join('')}
              </div>
              <p class="fc-note">Choose a line, then click edges to add or remove it.</p>
            </div>
          </div>
        </section>
        <section data-pane="fill" hidden>
          <label>Background color <input name="fill" type="color" value="${(look.fill ?? '#ffffff').toLowerCase()}"></label>
          <label><input name="nofill" type="checkbox"${look.fill ? '' : ' checked'}> No color</label>
        </section>
        <div class="fc-bar"><button type="button" data-act="cancel">Cancel</button><button type="button" data-act="ok" class="primary">OK</button></div>
      </div>`;
    this.el.hidden = false;
    this.showTab(this.tab);
    this.wire();
    this.refresh();
    this.q<HTMLElement>(`[data-tab="${this.tab}"]`).focus();
  }

  private showTab(t: string) {
    this.tab = t;
    for (const b of this.el.querySelectorAll<HTMLElement>('[data-tab]')) b.setAttribute('aria-selected', String(b.dataset.tab === t));
    for (const p of this.el.querySelectorAll<HTMLElement>('[data-pane]')) p.hidden = p.dataset.pane !== t;
  }

  private wire() {
    this.el.querySelector('.fc-tabs')!.addEventListener('click', (e) => {
      const t = (e.target as HTMLElement).closest<HTMLElement>('[data-tab]')?.dataset.tab;
      if (t) this.showTab(t);
    });
    this.el.addEventListener('input', () => this.refresh());
    this.el.addEventListener('change', (e) => {
      const n = (e.target as HTMLInputElement).name;
      if (n === 'fill') this.q<HTMLInputElement>('[name="nofill"]').checked = false;
      if (n === 'bcolor') this.q<HTMLInputElement>('[name="bauto"]').checked = false;
      this.refresh();
    });
    this.el.addEventListener('click', (e) => {
      const b = (e.target as HTMLElement).closest<HTMLButtonElement>('button');
      if (!b) return;
      if (b.dataset.act === 'ok') this.ok();
      else if (b.dataset.act === 'cancel') this.close();
      else if (b.dataset.act === 'autocolor') {
        this.q<HTMLInputElement>('[name="color"]').dataset.auto = '1';
        this.refresh();
      } else if (b.dataset.preset) {
        const line = this.line();
        const all: Edge[] = ['top', 'bottom', 'left', 'right', 'inH', 'inV'];
        if (b.dataset.preset === 'none') for (const e of all) this.edges.set(e, null);
        else for (const e of b.dataset.preset === 'outline' ? (['top', 'bottom', 'left', 'right'] as Edge[]) : (['inH', 'inV'] as Edge[])) this.edges.set(e, line);
        this.refresh();
      } else if (b.dataset.edge) {
        const e = b.dataset.edge as Edge;
        this.edges.set(e, this.edges.get(e) ? null : this.line());
        this.refresh();
      }
    });
    this.q<HTMLInputElement>('[name="color"]').addEventListener('input', (e) => delete (e.target as HTMLElement).dataset.auto);
  }

  /** The chosen border: style, and colour unless automatic (`thin #FF0000`). */
  private line(): string {
    const style = this.q<HTMLSelectElement>('[name="line"]').value;
    return this.q<HTMLInputElement>('[name="bauto"]').checked ? style : `${style} ${this.q<HTMLInputElement>('[name="bcolor"]').value.toUpperCase()}`;
  }

  private category(): NumberCategory {
    return this.q<HTMLSelectElement>('[name="cat"]').value as NumberCategory;
  }

  private code(): string {
    const v = (n: string) => this.q<HTMLInputElement>(`[name="${n}"]`);
    const cat = this.category();
    const pick = cat === 'Date' ? v('date').value : cat === 'Time' ? v('time').value : v('frac').value;
    return numberCode(cat, {
      decimals: Number(v('dec').value) || 0,
      thousands: v('thou').checked,
      negative: v('neg').value as Negative,
      symbol: v('sym').value,
      pick,
      custom: v('custom').value,
    });
  }

  private refresh() {
    const cat = this.category();
    for (const el of this.el.querySelectorAll<HTMLElement>('[data-for]')) el.hidden = !el.dataset.for!.split(' ').includes(cat);
    const code = this.code();
    this.q<HTMLOutputElement>('[name="sample"]').textContent = this.host.sample(code) || ' ';
    if (cat !== 'Custom') this.q<HTMLInputElement>('[name="custom"]').value = code;
    // The font preview.
    const p = this.q<HTMLElement>('[name="preview"]');
    const style = this.q<HTMLSelectElement>('[name="style"]').value;
    const color = this.q<HTMLInputElement>('[name="color"]');
    p.style.fontFamily = this.q<HTMLInputElement>('[name="font"]').value || 'var(--cell-font)';
    p.style.fontWeight = style.includes('b') ? '700' : '400';
    p.style.fontStyle = style.includes('i') ? 'italic' : 'normal';
    p.style.textDecoration = [this.q<HTMLSelectElement>('[name="u"]').value ? 'underline' : '', this.q<HTMLInputElement>('[name="strike"]').checked ? 'line-through' : ''].filter(Boolean).join(' ') || 'none';
    p.style.color = color.dataset.auto ? '' : color.value;
    for (const b of this.el.querySelectorAll<HTMLButtonElement>('[data-edge]')) b.setAttribute('aria-pressed', String(!!this.edges.get(b.dataset.edge as Edge)));
  }

  private ok() {
    const v = (n: string) => this.q<HTMLInputElement>(`[name="${n}"]`);
    const s = this.start.look;
    const code = this.code();
    // Only what was changed applies, as in Excel: everything else in each cell stays.
    const changes: Partial<Look> = {};
    const del: (keyof Look)[] = [];
    const set = <K extends keyof Look>(k: K, val: Look[K] | undefined, was: Look[K] | undefined) => {
      if (val === was) return;
      if (val === undefined) del.push(k);
      else changes[k] = val;
    };
    set('h', v('h').value || undefined, s.h);
    set('v', v('v').value || undefined, s.v);
    set('wrap', v('wrap').checked ? 1 : undefined, s.wrap);
    set('font', v('font').value.trim() || undefined, s.font);
    const style = v('style').value;
    set('b', style.includes('b') ? 1 : undefined, s.b);
    set('i', style.includes('i') ? 1 : undefined, s.i);
    const sz = Number(v('sz').value);
    set('sz', sz > 0 ? sz : undefined, s.sz);
    set('u', v('u').value ? 1 : undefined, s.u);
    set('s', v('strike').checked ? 1 : undefined, s.s);
    // Text colour: Automatic clears it; a colour picked (different from what it opened with) sets it.
    const color = v('color');
    if (color.dataset.auto) set('color', undefined, s.color);
    else if (color.value.toUpperCase() !== (s.color ?? '#000000').toUpperCase()) set('color', color.value.toUpperCase(), s.color);
    set('fill', v('nofill').checked ? undefined : v('fill').value.toUpperCase(), s.fill?.toUpperCase());
    const edges = new Map(this.edges);
    const touched = Object.keys(changes).length || del.length || edges.size;
    const lookEdit = touched
      ? (l: Look, r: number, c: number, rect: Rect): Look => {
          const out: Look = { ...l, ...changes };
          for (const k of del) delete out[k];
          const put = (k: 'bt' | 'bb' | 'bl' | 'br', e: Edge) => {
            if (!edges.has(e)) return;
            const val = edges.get(e);
            if (val) out[k] = val;
            else delete out[k];
          };
          if (r === rect.r0) put('bt', 'top');
          if (r === rect.r1) put('bb', 'bottom');
          if (c === rect.c0) put('bl', 'left');
          if (c === rect.c1) put('br', 'right');
          if (r > rect.r0) put('bt', 'inH');
          if (r < rect.r1) put('bb', 'inH');
          if (c > rect.c0) put('bl', 'inV');
          if (c < rect.c1) put('br', 'inV');
          return out;
        }
      : null;
    const newCode = code !== this.start.code ? code : null;
    this.close();
    if (lookEdit || newCode !== null) this.host.apply(lookEdit, newCode);
    const merge = v('merge').checked;
    if (merge !== this.start.merged) this.host.merge(merge);
  }

  close() {
    this.el.hidden = true;
    this.host.focus();
  }
}
