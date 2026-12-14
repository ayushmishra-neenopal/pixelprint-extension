// A table visual's own look (the builder's "Table style" section): its font, text size and
// colours, saved on the visual's settings (SheetSetting.style) and the same in the builder and
// every export (PDF, PowerPoint, Word, Excel).
//
// Nothing set = today's look: 7.5 pt, the report's font, colours from the report style (theme)
// and the brand colour. The text size decides how tall a table's rows are, so a bigger size
// shows fewer rows per page and the rest continue on the next pages, the same in every format:
// the builder and the exporters all split a table with tableMetrics() below.

import { brandTextColor, contrastText } from './template';
import type { ReportTheme } from './theme';

export type TableFont = 'sans' | 'serif' | 'mono';

export interface TableStyle {
  /** absent: sans (the report's font) */
  font?: TableFont;
  /** points, 6–16 in 0.5 steps; absent: 7.5 */
  size?: number;
  /** body text colour, #RRGGBB; absent: dark grey. Conditional formatting still wins. */
  text?: string;
  /** column header background, #RRGGBB; absent: the report style's (brand colour, or none for Minimal) */
  headFill?: string;
  /** column header text, #RRGGBB; absent: readable on the header background */
  headText?: string;
  /** striped rows; absent: the report style's */
  stripes?: boolean;
}

export const DEFAULT_TABLE_SIZE = 7.5;
export const MIN_TABLE_SIZE = 6;
export const MAX_TABLE_SIZE = 16;
/** The sizes offered in the builder. */
export const TABLE_SIZES = [6, 6.5, 7, 7.5, 8, 8.5, 9, 10, 11, 12, 13, 14, 16];

export const TABLE_FONTS: Record<TableFont, { label: string; pdf: string; office: string; css: string; excelFamily: number }> = {
  // sans stays what every table uses today: Roboto in the PDF, Calibri in Office
  sans: { label: 'Sans serif', pdf: 'Roboto', office: 'Calibri', css: 'Roboto, Calibri, "Segoe UI", Arial, sans-serif', excelFamily: 2 },
  // the PDF's standard Times / Courier (not embedded: every viewer has them); Office gets the
  // fonts every Windows and Mac install has, with the same widths
  serif: { label: 'Serif', pdf: 'Times', office: 'Times New Roman', css: '"Times New Roman", Times, serif', excelFamily: 1 },
  mono: { label: 'Monospace', pdf: 'Courier', office: 'Courier New', css: '"Courier New", Courier, monospace', excelFamily: 3 },
};

const HEX = /^#[0-9a-f]{6}$/i;
/** A colour as #RRGGBB (upper case), or undefined when it isn't one. */
export function cleanColor(c: unknown): string | undefined {
  if (typeof c !== 'string') return undefined;
  const t = c.trim();
  return HEX.test(t) ? t.toUpperCase() : /^[0-9a-f]{6}$/i.test(t) ? `#${t.toUpperCase()}` : undefined;
}

/** The text size, kept to 6–16 pt in 0.5 steps. */
export function tableSize(style: TableStyle | undefined): number {
  const s = Number(style?.size);
  if (!Number.isFinite(s) || s <= 0) return DEFAULT_TABLE_SIZE;
  return Math.min(MAX_TABLE_SIZE, Math.max(MIN_TABLE_SIZE, Math.round(s * 2) / 2));
}

export const tableFont = (style: TableStyle | undefined): TableFont => (style?.font === 'serif' || style?.font === 'mono' ? style.font : 'sans');

/** Only what's set and valid (absent fields = the report's look), or undefined when nothing is. */
export function cleanTableStyle(style: unknown): TableStyle | undefined {
  if (!style || typeof style !== 'object') return undefined;
  const s = style as TableStyle;
  const out: TableStyle = {};
  if (s.font === 'serif' || s.font === 'mono') out.font = s.font;
  if (s.size !== undefined && tableSize(s) !== DEFAULT_TABLE_SIZE) out.size = tableSize(s);
  const text = cleanColor(s.text);
  if (text) out.text = text;
  const headFill = cleanColor(s.headFill);
  if (headFill) out.headFill = headFill;
  const headText = cleanColor(s.headText);
  if (headText) out.headText = headText;
  if (typeof s.stripes === 'boolean') out.stripes = s.stripes;
  return Object.keys(out).length ? out : undefined;
}

/**
 * A table's sizes in points, from its text size only (never its font, so changing the font
 * never moves a page break). At 7.5 pt these are exactly the sizes every table has always had
 * (rows 14 pt, a two-line column header 23 pt), so a table without a style splits as before.
 *
 * A row holds one line of text (the tallest of the fonts: Roboto, 1.172 em) with padding above
 * and below and the 0.8 pt rule under the column header; a header holds two lines.
 */
export interface TableMetrics {
  fontSize: number;
  rowPt: number;
  headerPt: number;
  /** padding above and below a cell's text */
  padY: number;
  /** a Form record's heading line */
  titleSize: number;
  /** average character width in em, for cutting a cell's text to one line */
  charEm: number;
  /** the narrowest a column gets */
  minColPt: number;
}

const LINE_EM = 1.1719; // Roboto's ascender − descender, the tallest of the table fonts
const up20 = (x: number) => Math.ceil(x * 20 - 1e-9) / 20; // up to 0.05 pt

export function tableMetrics(style: TableStyle | undefined): TableMetrics {
  const f = tableSize(style);
  const k = f / DEFAULT_TABLE_SIZE;
  const padY = 2.2 * k;
  return {
    fontSize: f,
    rowPt: Math.max(14 * k, up20(f * LINE_EM + 2 * padY + 0.8)),
    headerPt: Math.max(23 * k, up20(2 * f * LINE_EM + 2 * padY + 1)),
    padY,
    titleSize: f + 1,
    charEm: tableFont(style) === 'mono' ? 0.6 : 0.52,
    minColPt: 14 * k,
  };
}

export const DEFAULT_METRICS: TableMetrics = tableMetrics(undefined);

/** A table's look, decided once for the builder and every export. Colours are #RRGGBB. */
export interface TableLook {
  font: TableFont;
  metrics: TableMetrics;
  /** body text; undefined: the format's usual dark grey */
  text?: string;
  /** header background; undefined: no fill (a brand-coloured rule under the header instead) */
  headFill?: string;
  /** header text */
  headText: string;
  /** stripe every other row */
  stripes: boolean;
  /** true when the person set anything (Excel keeps its own default font and size otherwise) */
  styled: boolean;
}

export function tableLook(style: TableStyle | undefined, theme: ReportTheme, brandColor: string): TableLook {
  const s = cleanTableStyle(style);
  const headFill = s?.headFill ?? (theme.headerFill ? cleanColor(brandColor) ?? brandColor : undefined);
  return {
    font: tableFont(s),
    metrics: tableMetrics(s),
    text: s?.text,
    headFill,
    headText: s?.headText ?? (headFill ? contrastText(headFill) : brandTextColor(brandColor)),
    stripes: s?.stripes ?? theme.zebra,
    styled: !!s,
  };
}

/** For the builder's summary line: "Serif · 12 pt · own colours". */
export function describeTableStyle(style: TableStyle | undefined): string {
  const s = cleanTableStyle(style);
  if (!s) return 'Report style · 7.5 pt';
  const parts = [s.font ? TABLE_FONTS[s.font].label : 'Sans serif', `${tableSize(s)} pt`];
  if (s.text || s.headFill || s.headText) parts.push('own colours');
  if (s.stripes !== undefined) parts.push(s.stripes ? 'striped' : 'no stripes');
  return parts.join(' · ');
}
