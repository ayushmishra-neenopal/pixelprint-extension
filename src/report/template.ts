import type { PdfOptions } from '../export/pdf';
import type { AppliedFilter } from '../tableau/filters';
import type { ParameterValue } from '../tableau/parameters';
import type { SheetData } from '../tableau/sheets';
import { cleanColumnName } from './columns';
import { resolveScale, type ColorScale, type CondRule } from './conditional';
import type { ReportThemeId } from './theme';
import type { TableStyle } from './tableStyle';
import { presetText, type FormatPreset } from './formats';

// The report template (≈ a small .rdl): what goes into the report and how it is labelled.
// Stored as JSON in the workbook's extension settings, so it travels with the .twbx.

export const TEMPLATE_SETTINGS_KEY = 'pixelprint.template';
export const SCHEMA_VERSION = 1;

export interface ColumnSetting {
  name: string; // Tableau field name, e.g. "AGG(Amount (densified))" (the link to the data)
  id?: string; // Tableau field id, e.g. "[federated.x].[sum:Amount:qk]": survives a caption rename (4d)
  dataType?: string; // type when saved, to detect type changes (4d)
  show: boolean;
  label: string; // header in the report; '' = cleaned field name
  format: FormatPreset; // 'auto' = as Tableau formats it
  symbol: string; // currency symbol for the currency presets
  group?: boolean; // 5a: group the report by this column (the first ticked one); shown as a band, not a column
  total?: TotalKind; // 5a: subtotal per group + grand total ('none' when absent)
  rules?: CondRule[]; // 5b: conditional formatting, first match wins
  scale?: ColorScale; // a colour scale over the column's numbers (rules win over it)
  recordTitle?: boolean; // 5f: in a Form layout, this column's value is each record's heading
}

export type TotalKind = 'none' | 'sum' | 'avg' | 'min' | 'max' | 'count';

export interface SheetSetting {
  name: string; // Tableau worksheet name (the link to the data)
  zoneId?: number; // id of the sheet's dashboard object: survives a sheet rename (4d)
  include: boolean;
  title: string; // shown in the report; '' = the worksheet name
  columns: ColumnSetting[]; // array order = column order in the report
  pageBreakPerGroup?: boolean; // 5a: PDF starts every group on a new page
  grandTotal?: boolean; // 5a: total row at the end (default true when any column has a total)
  layout?: 'table' | 'form'; // 5f: table (default) or one label/value block per row
  formPerLine?: 1 | 2 | 3; // 5f: label/value pairs per line (default 2)
  formPageBreak?: boolean; // 5f: one record per page / slide
  chart?: ChartSetting; // 5c: one chart drawn from the sheet's data (absent = no chart)
  style?: TableStyle; // a table's font, text size and colours (builder: Table style); absent = the report's look
}

// ---------- 5c charts ----------

/** A sheet column referenced by a chart: the name, plus the field id that survives a caption rename. */
export interface ChartField {
  name: string;
  id?: string;
}

export type ChartPlacement = 'none' | 'above' | 'below' | 'only';
/** column = vertical bars, bar = horizontal bars; combo = each series picks column / line / area */
export type ChartType = 'column' | 'bar' | 'line' | 'area' | 'combo';
export type SeriesKind = 'column' | 'line' | 'area';
/** How rows that fall on the same point (same date/period, same split value) are combined. */
export type ChartAgg = 'sum' | 'avg' | 'last' | 'min' | 'max';
export type TimeGrain = 'none' | 'week' | 'month' | 'quarter' | 'year';

export interface ChartSeriesSetting extends ChartField {
  kind: SeriesKind; // used when the chart type is combo
  axis: 'left' | 'right';
  agg: ChartAgg; // a balance takes the period's LAST value, a flow the SUM
  color?: string; // '' / absent = automatic (brand colour for one series, else Tableau 10)
}

export interface ChartSetting {
  placement: ChartPlacement;
  /**
   * Where the chart comes from. 'pixelprint' (default): drawn from the settings below.
   * 'tableau': the Tableau visual from the sheet, read when exporting. Bars, lines and areas
   * become editable charts; any other visual (pie, scatter, map …) is drawn by Tableau and
   * goes in as a picture.
   */
  source?: 'pixelprint' | 'tableau';
  type: ChartType;
  x?: ChartField; // category or date axis
  series: ChartSeriesSetting[]; // the measures drawn, in this order
  splitBy?: ChartField; // one series per value (e.g. per currency)
  colors?: Record<string, string>; // 5c-5: split value → colour, saved so a value keeps its colour whatever the filters
  panelBy?: ChartField; // 5c-5: small multiples, one chart per value (e.g. per currency)
  panelScale?: 'same' | 'own'; // 5c-5: panels on one scale (default, as Tableau) or each on its own
  grain: TimeGrain; // date axes only
  height: 'S' | 'M' | 'L';
  title?: string; // '' = automatic ("Balance by date")
  legend: boolean;
  labels: boolean; // value labels on the marks
  stacked?: boolean; // columns/bars of a split stacked on top of each other (Tableau's default for bars coloured by a dimension)
  /**
   * A KPI tile (Tableau visual): the colour of its change line's arrow. Tableau doesn't pass the
   * sheet's label colours on, so it's set here. 'up-good' (default): ▲ green, ▼ red; 'up-bad'
   * (costs, clawbacks): ▲ red, ▼ green; 'neutral': grey.
   */
  kpiChange?: 'up-good' | 'up-bad' | 'neutral';
  /** A KPI tile's value colour: '' automatic, 'brand', or #RRGGBB. */
  kpiColor?: string;
}

export const DEFAULT_SYMBOL = '$';

export interface FieldSetting {
  id?: string; // Tableau filter field id / parameter id: survives a rename (4d)
  show: boolean;
  label: string; // shown in the report; '' = Tableau's name, cleaned
}

export type NegativeStyle = 'tableau' | 'brackets' | 'minus';

export interface Branding {
  logo: string; // data:image/jpeg;base64,… ('' = PixelPrint placeholder)
  color: string; // #RRGGBB used for titles, headings and the table header
}

export const DEFAULT_BRAND_COLOR = '#1F4E79';
export const MAX_LOGO_CHARS = 150_000; // keep workbook settings small; Tableau documents no limit

export interface ReportTemplate {
  schemaVersion: typeof SCHEMA_VERSION;
  revision: number; // +1 on every save; recorded in each file's fingerprint (roadmap Q4)
  savedAt: string; // ISO time of the last save, '' if never saved
  title: string; // '' = dashboard name
  subtitle: string;
  footerText: string;
  sheets: SheetSetting[]; // array order = report order
  filters: Record<string, FieldSetting>; // key: Tableau field name
  showUnfilteredFilters: boolean; // list filters set to "All"
  parameters: Record<string, FieldSetting>; // key: parameter name
  pdf: PdfOptions;
  branding: Branding;
  negatives: NegativeStyle; // how negative numbers are written in PDF and Excel
  negativeRed?: boolean; // 5b: negative numbers in red (PDF text colour, Excel [Red] format)
  coverPage?: boolean; // 5d: cover page (PDF) / Cover tab (Excel)
  coverNote?: string; // 5d: free text on the cover, e.g. "Prepared for: Treasury team" (multi-line)
  contents?: boolean; // 5d: table of contents (PDF page / Excel links on the Cover tab)
  contentsGroups?: boolean; // 5d: list the groups (5a) under each sheet; default true
  watermark?: string; // 5d: e.g. "CONFIDENTIAL" on every PDF page; '' = none
  theme?: ReportThemeId; // 6e: look of tables in the outputs (default classic)
  zeroDash?: boolean; // 6f: a number that shows as zero is written "–" (accounting); Excel: zero section
  accountingTotals?: boolean; // 6f: double underline under the final total's numbers (grand total, else each group total)
}

/** What the dashboard currently offers; the dialog edits the template against this. */
export interface Inventory {
  dashboard: string;
  sheets: InventorySheet[];
  filters: Array<{ field: string; id?: string; sheets: string[] }>;
  parameters: Array<{ name: string; id?: string; value: string }>;
}

export interface InventoryColumn {
  name: string;
  id?: string;
  dataType: string;
}

export interface InventorySheet {
  name: string;
  zoneId?: number;
  columns: InventoryColumn[];
}

export const defaultColumn = (c: InventoryColumn): ColumnSetting => ({
  name: c.name,
  id: c.id,
  dataType: c.dataType,
  show: true,
  label: '',
  format: 'auto',
  symbol: DEFAULT_SYMBOL,
});

export const defaultSheet = (s: InventorySheet): SheetSetting => ({
  name: s.name,
  zoneId: s.zoneId,
  include: s.columns.length > 1, // tables in, single-column text/icon sheets out
  title: '',
  columns: s.columns.map(defaultColumn),
});

export function defaultTemplate(inv: Inventory): ReportTemplate {
  return {
    schemaVersion: SCHEMA_VERSION,
    revision: 0,
    savedAt: '',
    title: '',
    subtitle: '',
    footerText: '',
    sheets: inv.sheets.map(defaultSheet),
    filters: Object.fromEntries(inv.filters.map((f) => [f.field, { id: f.id, show: true, label: '' }])),
    showUnfilteredFilters: true,
    // Tableau returns every workbook parameter, most unrelated to the dashboard: opt in.
    parameters: Object.fromEntries(inv.parameters.map((p) => [p.name, { id: p.id, show: false, label: '' }])),
    pdf: { pageSize: 'A4', orientation: 'auto' },
    branding: { logo: '', color: DEFAULT_BRAND_COLOR },
    negatives: 'tableau',
  };
}

/** Parse saved JSON; null when absent, broken or from an unknown schema. */
export function parseTemplate(json: string | undefined): ReportTemplate | null {
  if (!json) return null;
  try {
    const t = JSON.parse(json) as Partial<ReportTemplate>;
    if (t.schemaVersion !== SCHEMA_VERSION || !Array.isArray(t.sheets)) return null;
    return t as ReportTemplate;
  } catch {
    return null;
  }
}

export function fieldLabel(name: string, setting: FieldSetting | undefined): string {
  return setting?.label.trim() || cleanColumnName(name);
}

/** Filters as the report should print them: hidden ones dropped, labels applied. */
export function templateFilters(tpl: ReportTemplate, filters: AppliedFilter[]): AppliedFilter[] {
  return filters
    .filter((f) => tpl.filters[f.field]?.show ?? true)
    .filter((f) => tpl.showUnfilteredFilters || !f.isAll)
    .map((f) => ({ ...f, field: fieldLabel(f.field, tpl.filters[f.field]) }));
}

/** Only the parameters the author opted in, labels applied. */
export function templateParameters(tpl: ReportTemplate, params: ParameterValue[]): ParameterValue[] {
  return params
    .filter((p) => tpl.parameters[p.name]?.show ?? false)
    .map((p) => ({ ...p, name: fieldLabel(p.name, tpl.parameters[p.name]) }));
}

/**
 * Rewrite a negative number's Tableau text in the chosen style, keeping its currency/units:
 * "$-453.36" → brackets "($453.36)", minus "-$453.36". Non-negative values are untouched.
 */
export function restyleNegative(text: string, value: unknown, style: NegativeStyle): string {
  if (style === 'tableau' || typeof value !== 'number' || value >= 0 || !text) return text;
  const core = text.trim().replace(/[−‐-–-]/g, '').replace(/^\((.*)\)$/, '$1').trim();
  return style === 'brackets' ? `(${core})` : `-${core}`;
}

/** The dash accountants write for zero (6f). */
export const ZERO_DASH = '–';

/**
 * A number's text as the report prints it: negatives in the template's style and, with
 * `zeroDash`, a value that SHOWS as zero ("$0.00", "-0.00", "0%") written as "–". Judged on
 * the text, so 0.001 printed as "0.00" also becomes a dash, as on an accountant's page.
 */
export function restyleNumber(text: string, value: unknown, negatives: NegativeStyle, zeroDash = false): string {
  if (zeroDash && showsZero(text, value)) return ZERO_DASH;
  return restyleNegative(text, value, negatives);
}

export function showsZero(text: string, value: unknown): boolean {
  return typeof value === 'number' && /0/.test(text) && !/[1-9]/.test(text);
}

/** Black or white, whichever reads better on the given background colour. */
export function contrastText(hex: string): '#FFFFFF' | '#1F2933' {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex);
  if (!m) return '#FFFFFF';
  const [r, g, b] = m.slice(1).map((h) => parseInt(h, 16) / 255).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  // Above ~0.18 dark text has the better WCAG contrast ratio than white.
  return luminance > 0.18 ? '#1F2933' : '#FFFFFF';
}

/**
 * The brand colour for TEXT (titles, headings, Minimal's column headers, band labels): darkened
 * in 12 % steps until it reaches WCAG AA (4.5:1) against the lightest brand tint text sits on
 * (88 % towards white), so also on white. Dark brand colours come back unchanged (the default
 * navy does); fills and rules keep the brand colour itself. Phase 6 test: a yellow brand
 * (#F2C94C) gave yellow titles and headers on white that could hardly be read.
 */
export function brandTextColor(hex: string): string {
  if (!/^#?[0-9a-f]{6}$/i.test(hex)) return hex;
  const bg = mixColor(hex, '#FFFFFF', 0.88);
  let c = hex.startsWith('#') ? hex.toUpperCase() : `#${hex.toUpperCase()}`;
  for (let i = 0; i < 16 && contrastRatio(c, bg) < 4.5; i++) c = mixColor(c, '#000000', 0.12);
  return c;
}

/** a → b by `amount` (0..1), as #RRGGBB. */
export function mixColor(a: string, b: string, amount: number): string {
  const pa = rgb(a);
  const pb = rgb(b);
  return '#' + pa.map((v, i) => Math.round(v + (pb[i] - v) * amount).toString(16).padStart(2, '0')).join('').toUpperCase();
}

export function contrastRatio(a: string, b: string): number {
  const [hi, lo] = [relLuminance(a), relLuminance(b)].sort((x, y) => y - x);
  return (hi + 0.05) / (lo + 0.05);
}

function rgb(hex: string): number[] {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex);
  return m ? m.slice(1).map((h) => parseInt(h, 16)) : [0, 0, 0];
}

function relLuminance(hex: string): number {
  const [r, g, b] = rgb(hex).map((v) => v / 255).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/**
 * Apply a sheet's column settings: keep only shown columns, in the template's order, with
 * labels and format overrides attached. Overridden values get their preset text (PDF/preview);
 * Excel uses the matching number format. Columns the template doesn't know stay, at the end.
 */
export function applyColumns(data: SheetData, setting: SheetSetting | undefined): SheetData {
  if (!setting?.columns?.length) return setting?.style ? { ...data, layout: { pageBreakPerGroup: false, grandTotal: true, ...data.layout, style: setting.style } } : data;
  const byName = new Map(setting.columns.map((c, i) => [c.name, { c, i }]));
  // Only the first grouping column counts; it is kept even when hidden (it becomes the band).
  const groupName = setting.columns.find((c) => c.group && data.columns.some((d) => d.name === c.name))?.name;
  // 5f: a Form layout's record-title column is kept even when hidden (it becomes the heading)
  const form = setting.layout === 'form';
  const titleName = form ? setting.columns.find((c) => c.recordTitle && c.name !== groupName && data.columns.some((d) => d.name === c.name))?.name : undefined;
  const order = data.columns
    .map((col, index) => ({ col, index, s: byName.get(col.name) }))
    .filter((x) => x.s?.c.show !== false || x.col.name === groupName || x.col.name === titleName)
    .sort((a, b) => (a.s?.i ?? 1e6 + a.index) - (b.s?.i ?? 1e6 + b.index));

  return {
    ...data,
    layout: {
      pageBreakPerGroup: !!groupName && !!setting.pageBreakPerGroup,
      grandTotal: setting.grandTotal ?? true,
      ...(form ? { form: { perLine: setting.formPerLine ?? 2, pageBreak: !!setting.formPageBreak } } : {}),
      ...(setting.style ? { style: setting.style } : {}),
    },
    columns: order.map(({ col, s, index }) => ({
      ...col,
      label: s?.c.label.trim() || undefined,
      preset: s?.c.format ?? 'auto',
      symbol: s?.c.symbol ?? DEFAULT_SYMBOL,
      group: col.name === groupName || undefined,
      total: s?.c.total && s.c.total !== 'none' ? s.c.total : undefined,
      rules: s?.c.rules?.length ? s.c.rules : undefined,
      scale: s?.c.scale && isNumberCol(col.dataType) ? resolveScale(s.c.scale, numbersOf(data, index)) : undefined,
      recordTitle: col.name === titleName || undefined,
    })),
    rows: data.rows.map((r) =>
      order.map(({ index, s }) => {
        const cell = r[index];
        const fmt = s?.c.format ?? 'auto';
        if (fmt === 'auto' || !cell || cell.value === null) return cell;
        return { ...cell, text: presetText(fmt, s!.c.symbol, cell.value) ?? cell.text };
      }),
    ),
  };
}

const isNumberCol = (t: string) => t === 'int' || t === 'float';
const numbersOf = (data: SheetData, index: number): number[] => data.rows.map((r) => r[index]?.value).filter((v): v is number => typeof v === 'number');

export function sheetTitle(tpl: ReportTemplate, sheet: string): string {
  return tpl.sheets.find((s) => s.name === sheet)?.title.trim() || sheet;
}
