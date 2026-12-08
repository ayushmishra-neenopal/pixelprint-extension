import { cleanColumnName, formatNumberLike, inferNumberStyle, toExcelDate, type NumberStyle } from '../report/columns';
import { presetKind, type FormatPreset } from '../report/formats';
import { localId } from '../report/compat';
import {
  DEFAULT_BRAND_COLOR,
  restyleNegative,
  type ChartAgg,
  type ChartField,
  type ChartSetting,
  type NegativeStyle,
  type ReportTemplate,
  type SeriesKind,
  type SheetSetting,
  type TimeGrain,
} from '../report/template';
import type { SheetColumn, SheetData } from '../tableau/sheets';
import type { CrossTable } from './crossTable';
import type { Treemap } from './treemap';
import type { PieData, ScatterData } from './shapes';

// Phase 5c: one chart per sheet, drawn again from the sheet's summary data (the rows
// PixelPrint already reads), not from Tableau's own chart engine. This module turns rows
// into a ChartModel; renderers draw the model (ECharts SVG for the PDF, preview and Proof
// now; native PowerPoint, Word and Excel charts in 5c-2..4). Plain data only, so the model
// can be posted to the PDF worker. Doc 22 has the research behind it.
//
// Rules (doc 22 §4.4): every series takes the rows where ITS measure has a number, keyed by
// the x value and the split value; rows that fall on the same point are combined with the
// series' aggregation (a chart sheet sends one row per mark layer, with the other layer's
// measures empty). Values are Tableau's native numbers and dates, never the formatted text.

/** Tableau 10, Tableau's default palette, so most charts look like the sheet they come from. */
export const TABLEAU_10 = ['#4E79A7', '#F28E2B', '#E15759', '#76B7B2', '#59A14F', '#EDC948', '#B07AA1', '#FF9DA7', '#9C755F', '#BAB0AC'];
export const COLOR_NAMES = ['Blue', 'Orange', 'Red', 'Teal', 'Green', 'Yellow', 'Purple', 'Pink', 'Brown', 'Grey'];

/** Chart heights in points (PDF; the Proof draws points as px). */
export const CHART_HEIGHTS: Record<ChartSetting['height'], number> = { S: 160, M: 220, L: 300 };
/** 5c-5: "Other" (split values or panels beyond the limit) is always grey; values take the other nine. */
export const OTHER_COLOR = '#BAB0AC';
const VALUE_COLORS = TABLEAU_10.filter((c) => c !== OTHER_COLOR);
/** 5c-5 small multiples: more values than this → the 11 largest + "Other"; the plot height of ONE panel (points). */
export const MAX_PANELS = 12;
const KEEP_PANELS = 11;
export const PANEL_HEIGHTS: Record<ChartSetting['height'], number> = { S: 90, M: 120, L: 160 };
/** More split values than this: the largest 24 are kept, the rest combined as "Other". */
export const MAX_SPLIT_VALUES = 25;
const KEEP_SPLIT_VALUES = 24;
/** Above this many points a chart is hard to read: the chart suggests a time grain. */
export const MANY_POINTS = 5000;

export interface ChartSeries {
  name: string; // legend entry
  measure: string; // the measure's label
  split?: string; // the split value, when the chart is split
  kind: SeriesKind;
  axis: 0 | 1; // 0 = left (or bottom for horizontal bars), 1 = right
  color: string;
  values: Array<number | null>; // one per category
  style: NumberStyle; // how this measure is written (value labels): the column's report format, else Tableau's
}

export interface ChartAxis {
  title: string; // the measures on this axis
  style: NumberStyle; // how Tableau writes the first measure on it (prefix, %, decimals …)
}

export interface ChartModel {
  title: string; // drawn by the report itself (pdfmake can't draw bold text inside an SVG)
  caption: string; // e.g. "By month · Balance: last value in each month"
  horizontal: boolean; // horizontal bars
  xTitle: string;
  xType: 'time' | 'category';
  grain: TimeGrain; // dates combined per week, month … ('none' = days, or not dates); Excel (5c-4) formats its cells by it
  categories: Array<number | string>; // time: UTC ms of the day (or period start); category: label
  categoryLabels: string[];
  series: ChartSeries[];
  axes: ChartAxis[]; // [left] or [left, right]
  negatives: NegativeStyle;
  legend: boolean;
  labels: boolean;
  /** the column series (per axis) stacked on top of each other, as Tableau stacks bars coloured by a dimension */
  stacked?: boolean;
  height: number; // points; with panels, the plot height of ONE panel
  notes: string[]; // things the reader should know (Other, missing fields, partial data)
  pointCount: number;
  /**
   * 5c-5 small multiples: one chart per value of a field, on the categories above and the same
   * scale. When present the renderers draw these and use `series` (all rows together) only for
   * the legend and the colours.
   */
  panels?: Array<{ title: string; series: ChartSeries[] }>;
  panelField?: string; // the field's label, e.g. "Currency Code"
  panelOwnScale?: boolean; // each panel scaled to its own values (else one scale for all, panelScales)
}

/** A sheet's chart as it travels with the sheet's data to the exporters. */
export interface SheetChart {
  placement: 'above' | 'below' | 'only';
  model?: ChartModel; // absent when the chart couldn't be built (see problem)
  problem?: string;
  svg?: string; // rendered for the PDF: drawn 1 px = 1 pt
  width?: number;
  height?: number;
  /** "Tableau visual from the sheet": a text or highlight table, as an editable table (no model) */
  table?: CrossTable;
  /** "Tableau visual from the sheet": a visual Office can't edit, drawn by Tableau (no model) */
  picture?: ChartPicture;
  /** "Tableau visual from the sheet": the chart was rebuilt from the sheet's design */
  fromTableau?: boolean;
}

/** A chart drawn by Tableau's own engine (createVizImageAsync), as a picture. */
export interface ChartPicture {
  title: string;
  svg: string; // px size + viewBox (normaliseTableauSvg)
  width: number; // px
  height: number;
  notes: string[];
  /** a treemap: PowerPoint, Word and Excel draw it as their own (editable) Treemap chart; the picture is the fallback */
  treemap?: Treemap;
  /** a pie / a scatter plot: PowerPoint, Word and Excel draw it as their own (editable) chart; the picture is the PDF's */
  pie?: PieData;
  scatter?: ScatterData;
  png?: { base64: string; data: Uint8Array; width: number; height: number }; // for Office, added before building the file
  /** Tableau's own image of the sheet (the helper): `png` is the picture, `svg` only wraps it */
  captured?: boolean;
}

export interface ChartBuildOptions {
  brandColor: string;
  negatives: NegativeStyle;
  /** label of a column in the report (template), by Tableau field name */
  labelOf?: (name: string) => string;
  /** the column's format override (template, 4c), by Tableau field name */
  formatOf?: (name: string) => { preset: FormatPreset; symbol: string } | undefined;
}

const AGG_WORDS: Record<ChartAgg, string> = { sum: 'total', avg: 'average', last: 'total on the last day', min: 'lowest', max: 'highest' };
const GRAIN_WORDS: Record<TimeGrain, string> = { none: 'day', week: 'week', month: 'month', quarter: 'quarter', year: 'year' };
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

export const isNumberType = (dataType: string | undefined) => dataType === 'int' || dataType === 'float';
export const isDateType = (dataType: string | undefined) => !!dataType?.startsWith('date');

/** Name first, then the field id without its data source part (it survives a caption rename, 4d). */
export function findColumn(columns: SheetColumn[], field: ChartField | undefined): number {
  if (!field) return -1;
  const byName = columns.findIndex((c) => c.name === field.name);
  if (byName >= 0 || !field.id) return byName;
  const id = localId(field.id);
  return columns.findIndex((c) => localId(c.id) === id);
}

/** A balance-like measure takes the period's last value; anything else is added up (doc 22 §6). */
export function defaultAgg(name: string): ChartAgg {
  return /balance|closing|opening|densified|position|level|stock|inventory|headcount|outstanding|ytd|running/i.test(name) ? 'last' : 'sum';
}

/** Brand colour, negative style and the report's column labels, from the template. */
export function chartOptionsFor(tpl: ReportTemplate | undefined, setting: SheetSetting | undefined): ChartBuildOptions {
  const columns = new Map((setting?.columns ?? []).map((c) => [c.name, c]));
  return {
    brandColor: tpl?.branding.color ?? DEFAULT_BRAND_COLOR,
    negatives: tpl?.negatives ?? 'tableau',
    labelOf: (name) => columns.get(name)?.label.trim() || cleanColumnName(name),
    formatOf: (name) => {
      const c = columns.get(name);
      return c ? { preset: c.format, symbol: c.symbol } : undefined;
    },
  };
}

/** Whether a sheet asks for a chart. */
export const wantsChart = (setting: SheetSetting | undefined): boolean => !!setting?.chart && setting.chart.placement !== 'none';

/** The chart a sheet asks for, or undefined when it has none. Built from ALL the sheet's columns (hidden ones too). */
export function buildSheetChart(raw: SheetData, setting: SheetSetting | undefined, opts: ChartBuildOptions): SheetChart | undefined {
  const chart = setting?.chart;
  if (!chart || chart.placement === 'none') return undefined;  const built = buildChartModel(raw, chart, opts);
  return 'problem' in built ? { placement: chart.placement, problem: built.problem } : { placement: chart.placement, model: built.model };
}

/**
 * The chart a setting asks for. 5c-5: with "one chart per" a field, every value of it gets a
 * panel built from its own rows, on the categories and colours of the chart of all rows, so the
 * panels line up and a value has the same colour in each.
 */
export function buildChartModel(data: SheetData, chart: ChartSetting, opts: ChartBuildOptions): { model: ChartModel } | { problem: string } {
  const cols = data.columns;
  const label = (i: number) => opts.labelOf?.(cols[i].name) || cleanColumnName(cols[i].name);
  const pi = findColumn(cols, chart.panelBy);
  const xi = findColumn(cols, chart.x);
  const si = findColumn(cols, chart.splitBy);
  // the colours of every split value in the data, so each panel colours a value the same way
  const splitValues = si >= 0 && si !== xi ? [...new Set(data.rows.map((r) => r[si]?.text || '(blank)'))] : [];
  const colors = si >= 0 ? splitColors(splitValues, chart.colors) : undefined;
  const base = { ...chart, panelBy: undefined, colors: colors ?? chart.colors };
  const all = buildSingleChart(data, base, opts);
  if ('problem' in all || !chart.panelBy) return all;
  if (pi < 0 || pi === xi || pi === si) {
    const why = pi < 0 ? `the field "${cleanColumnName(chart.panelBy.name)}" isn't in this sheet any more` : 'the field is already the x axis or the split';
    all.model.notes.unshift(`One chart for everything: ${why}`);
    return all;
  }

  // ---- panel values: first appearance; too many → the 11 largest + "Other" ----
  const panelOf = (r: SheetData['rows'][number]) => r[pi]?.text || '(blank)';
  const sizes = new Map<string, number>();
  const measureCols = chart.series.map((s) => findColumn(cols, s)).filter((i) => i >= 0);
  for (const r of data.rows) {
    const v = panelOf(r);
    sizes.set(v, (sizes.get(v) ?? 0) + measureCols.reduce((t, i) => t + Math.abs(typeof r[i]?.value === 'number' ? (r[i]!.value as number) : 0), 0));
  }
  let values = [...sizes.keys()];
  let other: Set<string> | undefined;
  const notes = [...all.model.notes];
  if (values.length > MAX_PANELS) {
    const keep = new Set([...values].sort((a, b) => (sizes.get(b) ?? 0) - (sizes.get(a) ?? 0)).slice(0, KEEP_PANELS));
    other = new Set(values.filter((v) => !keep.has(v)));
    notes.push(`${label(pi)}: one chart for each of the ${KEEP_PANELS} largest of ${values.length.toLocaleString('en-US')} values; the other ${other.size.toLocaleString('en-US')} share the "Other" chart`);
    values = [...values.filter((v) => keep.has(v)), 'Other'];
  }

  // ---- one chart per value, on the categories of the chart of all rows ----
  const at = new Map(all.model.categories.map((k, i) => [k, i]));
  let points = 0;
  const panels = values.map((v) => {
    const rows = data.rows.filter((r) => (v === 'Other' && other ? other.has(panelOf(r)) : panelOf(r) === v));
    const built = buildSingleChart({ ...data, rows }, base, opts);
    if ('problem' in built) return { title: v, series: [] as ChartSeries[] };
    const series = built.model.series.map((s) => {
      const aligned: Array<number | null> = all.model.categories.map(() => null);
      built.model.categories.forEach((k, i) => {
        const to = at.get(k);
        if (to !== undefined) aligned[to] = s.values[i];
      });
      points += aligned.filter((x) => x !== null).length;
      return { ...s, values: aligned };
    });
    return { title: v, series };
  });

  const m = all.model;
  const own = chart.panelScale === 'own';
  return {
    model: {
      ...m,
      title: chart.title?.trim() || `${m.title}, for each ${label(pi)}`,
      // the value axes have no names in the panels (a name longer than a panel is tall shrinks it): say them here
      caption: [
        `One chart per ${label(pi)}, ${own ? 'each on its own scale' : 'on the same scale'}`,
        m.axes.length > 1 ? `left axis: ${m.axes[0].title}, right axis: ${m.axes[1].title}` : '',
        m.caption,
      ]
        .filter(Boolean)
        .join(' · '),
      height: PANEL_HEIGHTS[chart.height] ?? PANEL_HEIGHTS.M,
      notes,
      pointCount: points,
      panels,
      panelField: label(pi),
      ...(own ? { panelOwnScale: true } : {}),
    },
  };
}

/**
 * Colours for split values (5c-5): the saved ones keep their colour whatever the filters; a
 * value seen for the first time gets a colour no saved value has, in alphabetical order.
 * "Other" is always grey.
 */
export function splitColors(values: string[], saved: Record<string, string> = {}): Record<string, string> {
  const valid = (c: string | undefined) => !!c && /^#[0-9a-f]{6}$/i.test(c);
  const out: Record<string, string> = {};
  const used = new Set(Object.values(saved).filter(valid).map((c) => c.toUpperCase()));
  for (const v of values) if (v !== 'Other' && valid(saved[v])) out[v] = saved[v].toUpperCase();
  let cycle = 0;
  for (const v of values.filter((x) => x !== 'Other' && !(x in out)).sort((a, b) => a.localeCompare(b))) {
    const c = VALUE_COLORS.find((x) => !used.has(x)) ?? VALUE_COLORS[cycle++ % VALUE_COLORS.length];
    out[v] = c;
    used.add(c);
  }
  if (values.includes('Other')) out.Other = OTHER_COLOR;
  return out;
}

/** Each panel as a chart of its own (5c-5), for renderers that draw one chart per panel (Office). */
export function panelModels(m: ChartModel): ChartModel[] {
  return (m.panels ?? []).map((p) => ({ ...m, title: p.title, series: p.series, panels: undefined, pointCount: p.series.length * m.categories.length }));
}

/**
 * The values an axis must reach: each series' numbers, and with stacked columns the stack
 * totals (positives and negatives stack apart, as in Office and Tableau).
 */
export function axisReach(m: Pick<ChartModel, 'stacked' | 'categories'>, series: ChartSeries[], axis: number): number[] {
  const own = series.filter((s) => s.axis === axis);
  const out = own.filter((s) => !(m.stacked && s.kind === 'column')).flatMap((s) => s.values.filter((v): v is number => typeof v === 'number'));
  const stack = own.filter((s) => m.stacked && s.kind === 'column');
  if (stack.length) {
    for (let i = 0; i < m.categories.length; i++) {
      const vs = stack.map((s) => s.values[i] ?? 0);
      out.push(vs.filter((v) => v > 0).reduce((a, b) => a + b, 0), vs.filter((v) => v < 0).reduce((a, b) => a + b, 0));
    }
  }
  return out;
}

/** The largest absolute number an axis shows (its K / M unit). */
export const axisMaxAbs = (m: ChartModel, axis: number) => Math.max(0, ...axisReach(m, m.series, axis).map(Math.abs));

/** A round axis range and step that every panel shares (5c-5), per value axis: Tableau's "same scale". */
export function panelScales(m: ChartModel, ticks = 4): Array<{ min: number; max: number; step: number }> {
  return m.axes.map((_, axis) => {
    const vals = (m.panels ?? []).flatMap((p) => axisReach(m, p.series, axis));
    return niceScale(Math.min(0, ...vals), Math.max(0, ...vals), ticks);
  });
}

/** The largest number on a shared axis: its unit (K, M) must suit every panel, not the panel's own values. */
export const scaleTop = (s: { min: number; max: number }) => Math.max(Math.abs(s.min), Math.abs(s.max));

/** Round axis bounds and a step of 1, 2, 2.5 or 5 × 10ⁿ giving about `ticks` intervals. */
export function niceScale(lo: number, hi: number, ticks = 4): { min: number; max: number; step: number } {
  if (!(hi > lo)) hi = lo + 1;
  const raw = (hi - lo) / ticks;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const n = raw / mag;
  const step = (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * mag;
  return { min: Math.floor(lo / step + 1e-9) * step, max: Math.ceil(hi / step - 1e-9) * step, step };
}

function buildSingleChart(data: SheetData, chart: ChartSetting, opts: ChartBuildOptions): { model: ChartModel } | { problem: string } {
  const cols = data.columns;
  const label = (i: number) => opts.labelOf?.(cols[i].name) || cleanColumnName(cols[i].name);
  const notes: string[] = [];

  const xi = findColumn(cols, chart.x);
  if (!chart.x) return { problem: 'No x axis chosen for the chart (Configure → Sheets and columns → Chart)' };
  if (xi < 0) return { problem: `The chart's x axis field "${cleanColumnName(chart.x.name)}" isn't in this sheet any more` };
  let si = findColumn(cols, chart.splitBy);
  if (chart.splitBy && si < 0) notes.push(`Not split: the field "${cleanColumnName(chart.splitBy.name)}" isn't in this sheet any more`);
  if (si === xi) si = -1;

  const wanted = chart.series.map((s) => ({ s, i: findColumn(cols, s) }));
  for (const w of wanted.filter((x) => x.i < 0)) notes.push(`"${cleanColumnName(w.s.name)}" isn't in this sheet any more, so it isn't drawn`);
  const series = wanted.filter((w) => w.i >= 0 && w.i !== xi && w.i !== si);
  if (series.length === 0) return { problem: 'The chart has no measure to draw: tick at least one under Chart in Configure' };

  const horizontal = chart.type === 'bar';
  const isDate = isDateType(cols[xi].dataType) || data.rows.some((r) => r[xi]?.value instanceof Date);
  const grain: TimeGrain = isDate ? chart.grain : 'none';
  const xType: ChartModel['xType'] = isDate && grain === 'none' && !horizontal ? 'time' : 'category';
  const kindOf = (k: SeriesKind): SeriesKind => (chart.type === 'combo' ? k : chart.type === 'bar' ? 'column' : chart.type);

  // ---- collect: key (date bucket or category text) × split value × series → values ----
  type Acc = { n: number; sum: number; min: number; max: number; last: number; lastAt: number };
  const keys = new Map<string | number, { label: string; at: number }>(); // first appearance order for categories
  const splits = new Map<string, number>(); // split value → total |value| (ranking for Other)
  const acc = series.map(() => new Map<string, Map<string | number, Acc>>()); // series → split → key → acc
  let combined = false;

  // "last value" = the value on the latest date. On a category axis that date comes from the
  // sheet's first date column (e.g. balance per currency on the last day), else the row order.
  const di = isDate ? xi : cols.findIndex((c, i) => isDateType(c.dataType) || data.rows.some((r) => r[i]?.value instanceof Date));
  data.rows.forEach((row, ri) => {
    const xc = row[xi];
    if (!xc || xc.value === null) return; // no x: Tableau draws nothing either
    let key: string | number;
    let at = di >= 0 ? (toExcelDate(row[di]?.value)?.getTime() ?? ri) : ri;
    if (isDate) {
      const d = toExcelDate(xc.value);
      if (!d) return;
      at = d.getTime();
      key = bucket(at, grain);
      if (!keys.has(key)) keys.set(key, { label: dateLabel(key, grain), at: key });
    } else {
      key = xc.text || String(xc.value);
      if (!keys.has(key)) keys.set(key, { label: key, at: ri });
    }
    const split = si >= 0 ? row[si]?.text || '(blank)' : '';
    series.forEach(({ i }, k) => {
      const v = row[i]?.value;
      if (typeof v !== 'number' || !Number.isFinite(v)) return;
      splits.set(split, (splits.get(split) ?? 0) + Math.abs(v));
      const bySplit = acc[k].get(split) ?? new Map<string | number, Acc>();
      acc[k].set(split, bySplit);
      const a = bySplit.get(key);
      if (!a) bySplit.set(key, { n: 1, sum: v, min: v, max: v, last: v, lastAt: at });
      else {
        combined = true;
        a.n++;
        a.sum += v;
        a.min = Math.min(a.min, v);
        a.max = Math.max(a.max, v);
        // "last" is for balances: they add up across rows of the same day (currencies, banks)
        // but not over time. So: the total of the rows on the latest day in the point.
        if (at > a.lastAt) {
          a.last = v;
          a.lastAt = at;
        } else if (at === a.lastAt) a.last += v;
      }
    });
  });

  if (keys.size === 0) return { problem: 'No rows to draw for the current filters' };
  const keyList = [...keys.entries()];
  if (isDate) keyList.sort((a, b) => (a[0] as number) - (b[0] as number));
  const categories = keyList.map(([k]) => k);
  const categoryLabels = keyList.map(([, v]) => v.label);

  // ---- split values: first appearance order; too many → largest 24 + Other ----
  let splitValues = [...splits.keys()];
  if (si < 0) splitValues = [''];
  let other: string[] = [];
  if (splitValues.length > MAX_SPLIT_VALUES) {
    const ranked = [...splitValues].sort((a, b) => (splits.get(b) ?? 0) - (splits.get(a) ?? 0));
    const keep = new Set(ranked.slice(0, KEEP_SPLIT_VALUES));
    other = splitValues.filter((v) => !keep.has(v));
    splitValues = [...splitValues.filter((v) => keep.has(v)), 'Other'];
    notes.push(`${label(si)}: the ${KEEP_SPLIT_VALUES} largest of ${(keep.size + other.length).toLocaleString('en-US')} values are shown; the other ${other.length.toLocaleString('en-US')} are combined as "Other"`);
  }

  const value = (a: Acc | undefined, agg: ChartAgg): number | null =>
    !a ? null : agg === 'sum' ? a.sum : agg === 'avg' ? a.sum / a.n : agg === 'min' ? a.min : agg === 'max' ? a.max : a.last;
  const combineOther = (vals: number[], agg: ChartAgg): number | null =>
    vals.length === 0 ? null : agg === 'min' ? Math.min(...vals) : agg === 'max' ? Math.max(...vals) : agg === 'avg' ? vals.reduce((x, y) => x + y, 0) / vals.length : vals.reduce((x, y) => x + y, 0);

  // how each measure is written on axes and labels: the column's report format (4c), else Tableau's
  const styles = series.map(({ i }) => measureStyle(data, i, opts.formatOf?.(cols[i].name)));

  // ---- series: measure × split value ----
  const measures = series.length;
  const split = si >= 0;
  const colorMap = split ? splitColors(splitValues, chart.colors) : {};
  const out: ChartSeries[] = [];
  series.forEach(({ s, i }, m) => {
    const measure = label(i);
    const axis: 0 | 1 = s.axis === 'right' && !horizontal ? 1 : 0;
    splitValues.forEach((sv, j) => {
      const values = categories.map((key) => {
        if (sv === 'Other' && other.length) return combineOther(other.map((o) => value(acc[m].get(o)?.get(key), s.agg)).filter((x): x is number => x !== null), s.agg);
        return value(acc[m].get(sv)?.get(key), s.agg);
      });
      if (split && values.every((v) => v === null)) return; // this split value has no data for this measure
      out.push({
        name: split ? (measures > 1 ? `${sv} · ${measure}` : sv) : measure,
        measure,
        split: split ? sv : undefined,
        kind: kindOf(s.kind),
        axis,
        color: seriesColor(s.color, opts.brandColor, m, measures === 1 && !split, split ? (sv === 'Other' ? OTHER_COLOR : colorMap[sv]) : undefined, m),
        values,
        style: styles[m],
      });
    });
  });
  if (out.length === 0) return { problem: 'The chosen measures have no numbers for the current filters' };
  // everything on the right axis = one axis, on the left
  if (out.every((x) => x.axis === 1)) out.forEach((x) => (x.axis = 0));

  const axes: ChartAxis[] = [0, 1]
    .filter((a) => out.some((x) => x.axis === a))
    .map((a) => {
      const on = series.map((x, m) => ({ ...x, m })).filter(({ s }) => (s.axis === 'right' && !horizontal ? 1 : 0) === a || out.every((x) => x.axis === 0));
      const own = (on.length ? on : [{ ...series[0], m: 0 }]).map(({ m }) => styles[m]);
      // one axis, one way of writing numbers: a symbol or % only when every measure on it agrees
      // (a € balance and a $ amount on one axis get plain numbers rather than a wrong symbol)
      const agree = own.every((st) => st.prefix === own[0].prefix && st.percent === own[0].percent);
      return { title: [...new Set(on.map(({ i }) => label(i)))].join(' / '), style: agree ? own[0] : { ...own[0], prefix: '', percent: false } };
    });

  // ---- caption: how points were combined, said only when it happened ----
  const parts: string[] = [];
  if (grain !== 'none') parts.push(`By ${GRAIN_WORDS[grain]}${grain === 'week' ? ' (weeks start on Sunday)' : ''}`);
  if (combined || grain !== 'none') {
    const per = grain !== 'none' ? ` in each ${GRAIN_WORDS[grain]}` : '';
    parts.push(series.map(({ s, i }) => `${label(i)}: ${AGG_WORDS[s.agg]}${per}`).join(', '));
  }
  const pointCount = categories.length * out.length;
  if (pointCount > MANY_POINTS) notes.push(`${pointCount.toLocaleString('en-US')} points: a time grain (week or month) would make this chart easier to read`);
  if (!data.isComplete) notes.push(`Drawn from the first ${data.rows.length.toLocaleString('en-US')} of ${data.totalRows.toLocaleString('en-US')} rows; exports use every row`);

  const measureNames = [...new Set(series.map(({ i }) => label(i)))];
  const autoTitle = `${measureNames.length <= 2 ? measureNames.join(' and ') : `${measureNames[0]} and ${measureNames.length - 1} more`} by ${label(xi)}${split ? `, per ${label(si)}` : ''}`;

  return {
    model: {
      title: chart.title?.trim() || autoTitle,
      caption: parts.join(' · '),
      horizontal,
      xTitle: label(xi),
      xType,
      grain,
      categories,
      categoryLabels,
      series: out,
      axes,
      negatives: opts.negatives,
      legend: chart.legend,
      labels: chart.labels,
      ...(chart.stacked && out.filter((s) => s.kind === 'column').length > 1 ? { stacked: true } : {}),
      height: CHART_HEIGHTS[chart.height] ?? CHART_HEIGHTS.M,
      notes,
      pointCount,
    },
  };
}

/** A measure's number style: read from Tableau's texts, then the column's format preset on top. */
function measureStyle(data: SheetData, i: number, format: { preset: FormatPreset; symbol: string } | undefined): NumberStyle {
  const texts = data.rows.map((r) => r[i]).filter((c) => c && typeof c.value === 'number' && c.text !== '').slice(0, 200).map((c) => c.text);
  const tableau = inferNumberStyle(texts, data.columns[i].dataType === 'int');
  const p = format?.preset;
  if (!p || p === 'auto' || presetKind(p) !== 'number') return tableau;
  const decimals = p === 'int' || p === 'cur0' || p === 'pct0' ? 0 : p === 'pct1' ? 1 : 2;
  // short (24.60M): one unit for the whole measure, by its largest value
  let unit = p === 'mil' || p === 'curmil' ? 'M' : '';
  if (p === 'short' || p === 'curshort') {
    const max = Math.max(0, ...data.rows.map((r) => (typeof r[i]?.value === 'number' ? Math.abs(r[i]!.value as number) : 0)));
    unit = max >= 1e9 ? 'B' : max >= 1e6 ? 'M' : max >= 1e3 ? 'K' : '';
  }
  return { ...tableau, prefix: p.startsWith('cur') ? format.symbol : '', percent: p.startsWith('pct'), unit, decimals, thousands: true, indian: false };
}

/**
 * Colour of one series. One series: the author's colour, else the brand colour. Several
 * measures, not split: the author's colour per measure, else Tableau 10 in order. Split: the
 * colour says the split value (Tableau 10 per value), so a second measure of the same value
 * is a lighter shade of it and authors' colours don't apply.
 */
function seriesColor(chosen: string | undefined, brand: string, index: number, lone: boolean, splitColor: string | undefined, measureIndex: number): string {
  const custom = chosen === 'brand' ? brand : chosen && /^#[0-9a-f]{6}$/i.test(chosen) ? chosen.toUpperCase() : '';
  if (lone) return custom || brand;
  if (!splitColor) return custom || TABLEAU_10[index % TABLEAU_10.length];
  return measureIndex > 0 ? lighten(splitColor, Math.min(0.6, 0.35 * measureIndex)) : splitColor;
}

function lighten(hex: string, amount: number): string {
  const c = hex.slice(1).match(/../g)!.map((h) => parseInt(h, 16));
  return '#' + c.map((v) => Math.round(v + (255 - v) * amount).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** Start of the period (UTC ms) a day falls in. Weeks start on Sunday, as Tableau's default. */
export function bucket(t: number, grain: TimeGrain): number {
  if (grain === 'none') return t;
  const d = new Date(t);
  const y = d.getUTCFullYear();
  const m = d.getUTCMonth();
  if (grain === 'year') return Date.UTC(y, 0, 1);
  if (grain === 'quarter') return Date.UTC(y, m - (m % 3), 1);
  if (grain === 'month') return Date.UTC(y, m, 1);
  return Date.UTC(y, m, d.getUTCDate() - d.getUTCDay()); // week
}

export function dateLabel(t: number, grain: TimeGrain): string {
  const d = new Date(t);
  const y = d.getUTCFullYear();
  const mon = MONTHS[d.getUTCMonth()];
  const dd = String(d.getUTCDate()).padStart(2, '0');
  if (grain === 'year') return String(y);
  if (grain === 'quarter') return `Q${Math.floor(d.getUTCMonth() / 3) + 1} ${y}`;
  if (grain === 'month') return `${mon} ${y}`;
  return `${dd}-${mon}-${String(y).slice(2)}`; // day, and the first day of a week
}

/** A day on a time axis: "01-Dec", or "01-Dec-24" when the chart spans more than one year. */
export function dayLabel(t: number, withYear: boolean): string {
  const d = new Date(t);
  return `${String(d.getUTCDate()).padStart(2, '0')}-${MONTHS[d.getUTCMonth()]}${withYear ? `-${String(d.getUTCFullYear()).slice(2)}` : ''}`;
}

const UNITS: Array<[number, string]> = [
  [1e12, 'T'],
  [1e9, 'B'],
  [1e6, 'M'],
  [1e3, 'K'],
];

/**
 * Short numbers in the measure's style: "$1.2M", "45K", "12%", negatives as the report writes
 * them. Axis ticks are round, so 1 decimal is enough; value labels (`significant` = 3) keep
 * three significant digits: "$1.45M", "$58.9K", "$911".
 */
export function axisNumber(v: number, style: NumberStyle, negatives: NegativeStyle, significant?: number): string {
  if (v === 0) return `${style.prefix}0${style.percent ? '%' : ''}`;
  const a = Math.abs(v);
  const digits = (x: number, short: number) => (significant ? Math.max(0, significant - String(Math.floor(x)).length) : x < 10 ? short : 0);
  let body: string;
  if (style.percent) body = `${trim((a * 100).toFixed(digits(a * 100, 1)))}%`;
  else {
    const unit = UNITS.find(([n]) => a >= n);
    body = unit
      ? `${trim((a / unit[0]).toFixed(digits(a / unit[0], 1)))}${unit[1]}`
      : trim(a.toFixed(significant ? Math.min(2, digits(a, 0)) : a < 10 && style.decimals > 0 ? Math.min(2, style.decimals) : 0));
  }
  if (v > 0) return `${style.prefix}${body}`;
  if (negatives === 'brackets' || (negatives === 'tableau' && style.parens)) return `(${style.prefix}${body})`;
  if (negatives === 'tableau' && style.minusAfterPrefix && style.prefix) return `${style.prefix}-${body}`;
  return `-${style.prefix}${body}`;
}

/**
 * 5c-2..4: an Office number format for a native chart's AXIS, in the measure's style, shortened
 * by the size of its largest value: "$1.2M" is `"$"#,##0.0,,"M"`. One unit for the whole axis
 * (ticks are round numbers); negatives follow the template; zero is a plain "$0".
 */
export function officeNumberFormat(style: NumberStyle, maxAbs: number, negatives: NegativeStyle, forLabels = false): string {
  const p = officePrefix(style);
  let core: string;
  if (style.percent) core = forLabels ? '0.0%' : '0%';
  else {
    const [scale, unit] = maxAbs >= 1e9 ? [',,,', 'B'] : maxAbs >= 1e6 ? [',,', 'M'] : maxAbs >= 1e4 ? [',', 'K'] : ['', ''];
    const decimals = unit ? (unit === 'K' ? (forLabels ? 1 : 0) : forLabels ? 2 : 1) : Math.min(2, style.decimals);
    core = `#,##0${decimals ? '.' + '0'.repeat(decimals) : ''}${scale}${unit ? `"${unit}"` : ''}`;
  }
  const pos = p + core;
  const neg =
    negatives === 'brackets' || (negatives === 'tableau' && style.parens)
      ? `(${pos})`
      : negatives === 'tableau' && style.minusAfterPrefix && p
        ? `${p}-${core}`
        : `-${pos}`;
  return `${pos};${neg};${p}0${style.percent ? '%' : ''}`;
}

/**
 * 5c-2..4: an Office number format for VALUE LABELS. Office can't hide overlapping labels or
 * pick a unit per label, but a format can switch units by size with two conditions:
 * `[>=1000000]"$"#,##0.00,,"M";[>=1000]"$"#,##0.0,"K";"$"#,##0` writes $1.45M, $58.9K, $480.
 * Conditions don't mix with a negative section, so a series with negatives keeps one unit.
 */
export function officeLabelFormat(style: NumberStyle, values: Array<number | null>, negatives: NegativeStyle): string {
  const nums = values.filter((v): v is number => typeof v === 'number');
  const maxAbs = Math.max(0, ...nums.map(Math.abs));
  if (style.percent || nums.some((v) => v < 0)) return officeNumberFormat(style, maxAbs, negatives, true);
  const p = officePrefix(style);
  const tiers: Array<[number, string, string, number]> = [
    [1e9, ',,,', 'B', 2],
    [1e6, ',,', 'M', 2],
    [1e3, ',', 'K', 1],
  ];
  const used = tiers.filter(([n]) => n <= maxAbs).slice(0, 2); // Office allows two conditions
  const plain = `${p}#,##0${style.decimals > 0 && maxAbs < 1e3 ? '.' + '0'.repeat(Math.min(2, style.decimals)) : ''}`;
  if (used.length === 0) return plain;
  // below the smallest tier used: plain numbers (e.g. M and K used → $480)
  return [...used.map(([n, scale, unit, d]) => `[>=${n}]${p}#,##0.${'0'.repeat(d)}${scale}"${unit}"`), plain].join(';');
}

const officePrefix = (style: NumberStyle) => (style.prefix ? `"${style.prefix.replace(/"/g, '')}"` : '');

/** A value in full, written the way the table writes the measure (Office charts' data, 5c-2..4). */
export function valueText(v: number, style: NumberStyle, negatives: NegativeStyle): string {
  return restyleNegative(formatNumberLike(style, v), v, negatives);
}

/** A value label on a chart: short, so labels don't collide ("$1.45M"); the table has the exact figure. */
export function labelText(v: number, style: NumberStyle, negatives: NegativeStyle): string {
  return axisNumber(v, style, negatives, 3);
}

function trim(s: string): string {
  return s.includes('.') ? s.replace(/\.?0+$/, '') : s;
}
