// The shapes of charts as the engine reports them (engine/src/chart.rs), apart
// from the drawing code in charts.ts, so the engine wrapper (also used by the
// co-editing session, which has no DOM) can name them.

/** A corner: [column, offset into it, row, offset into it], offsets in EMU. */
export type MarkerT = [number, number, number, number];
export type AnchorT =
  | { type: 'two'; from: MarkerT; to: MarkerT; edit?: 'twoCell' | 'oneCell' | 'absolute' }
  | { type: 'one'; from: MarkerT; ext: [number, number] }
  | { type: 'abs'; pos: [number, number]; ext: [number, number] };
export type DataT = { f: string | null; num: boolean; cache: (number | string | null)[]; fmt?: string; multi?: boolean } | null;
export type SeriesT = { name: DataT; cat: DataT; val: DataT };
export type ChartKind = 'column' | 'bar' | 'line' | 'pie' | 'doughnut' | 'scatter' | 'area';
export type Grouping = 'clustered' | 'stacked' | 'percent';
export type LegendPos = 'r' | 'l' | 't' | 'b' | 'tr';

export interface SeriesView {
  name: string;
  cats: string[];
  xs: (number | null)[];
  vals: (number | null)[];
}

/** An object as the engine reports it: the `add_chart` shape plus a live view for charts. */
export interface ChartObject {
  id: string;
  name: string;
  anchor: AnchorT;
  source?: { drawing: string; index: number };
  /** Set for objects xlsx-base keeps but doesn't draw (pictures, shapes, other chart types). */
  opaque?: string;
  kind?: ChartKind;
  grouping?: Grouping;
  markers?: boolean;
  title?: string | null;
  auto_title?: boolean;
  legend?: LegendPos | null;
  cat_title?: string | null;
  val_title?: string | null;
  series?: SeriesT[];
  view?: { title: string | null; series: SeriesView[] };
}
