import type { Cell, SheetColumn } from '../tableau/sheets';

// Phase 5b: conditional formatting. ≈ Power BI's "Conditional formatting → Rules" on a table
// column, or Excel's "Highlight Cells Rules". One engine decides the style of every cell, so
// the PDF, the Excel file and the panel preview always agree.
//
// Rules live on the template's column (so renames and Fix mapping carry them). The first
// matching rule wins. A "row" rule colours the whole data row; a "cell" rule only its cell
// (and that column's subtotals). Styles are fixed presets: readable on white and in print.

export type RuleOp = 'lt' | 'le' | 'gt' | 'ge' | 'eq' | 'ne' | 'between' | 'equals' | 'notequals' | 'contains' | 'blank';
export type StyleId = 'red' | 'green' | 'amber' | 'red-fill' | 'green-fill' | 'amber-fill' | 'blue-fill' | 'bold' | 'muted';

export interface CondRule {
  op: RuleOp;
  value: string; // number for numeric ops (as typed), text for text ops
  value2?: string; // upper bound for "between"
  style: StyleId;
  scope: 'cell' | 'row';
}

export interface CellStyle {
  color?: string; // #RRGGBB text
  fill?: string; // #RRGGBB background
  bold?: boolean;
}

export const STYLES: Record<StyleId, { label: string; style: CellStyle }> = {
  red: { label: 'Red text', style: { color: '#C0392B' } },
  green: { label: 'Green text', style: { color: '#1E7E34' } },
  amber: { label: 'Amber text', style: { color: '#B7791F' } },
  'red-fill': { label: 'Red fill', style: { fill: '#FDE2E1', color: '#8A1C12' } },
  'green-fill': { label: 'Green fill', style: { fill: '#DFF3E3', color: '#14532D' } },
  'amber-fill': { label: 'Amber fill', style: { fill: '#FEF0C7', color: '#7A4B00' } },
  'blue-fill': { label: 'Blue fill', style: { fill: '#E0ECFA', color: '#173A63' } },
  bold: { label: 'Bold', style: { bold: true } },
  muted: { label: 'Grey text', style: { color: '#7B8794' } },
};

export const NEGATIVE_RED = '#C0392B';

// ---------- colour scales ----------
// ≈ Excel's "Color Scales": each number in the column gets a colour between the low and the
// high colour (through a middle one), by where it sits between the column's lowest and highest
// value (or the numbers typed). Rules still win over the scale.

export type ScalePresetId = 'red-yellow-green' | 'green-yellow-red' | 'red-white-green' | 'white-blue' | 'white-green' | 'white-red' | 'blue-white-red';

export const SCALE_PRESETS: Record<ScalePresetId, { label: string; colors: string[] }> = {
  'red-yellow-green': { label: 'Red → Yellow → Green', colors: ['#F8696B', '#FFEB84', '#63BE7B'] },
  'green-yellow-red': { label: 'Green → Yellow → Red', colors: ['#63BE7B', '#FFEB84', '#F8696B'] },
  'red-white-green': { label: 'Red → White → Green', colors: ['#F8696B', '#FCFCFF', '#63BE7B'] },
  'blue-white-red': { label: 'Blue → White → Red', colors: ['#5A8AC6', '#FCFCFF', '#F8696B'] },
  'white-blue': { label: 'White → Blue', colors: ['#FCFCFF', '#5A8AC6'] },
  'white-green': { label: 'White → Green', colors: ['#FCFCFF', '#63BE7B'] },
  'white-red': { label: 'White → Red', colors: ['#FCFCFF', '#F8696B'] },
};

/** A column's colour scale, as set up (template / report). */
export interface ColorScale {
  preset: ScalePresetId;
  /** colour the cell's background (default) or its text */
  target?: 'fill' | 'text';
  /** typed low / middle / high points ('' / absent: the column's lowest, midpoint, highest) */
  min?: string;
  mid?: string;
  max?: string;
}

/** A colour scale with the numbers it runs between, worked out from the column's data. */
export interface ResolvedScale {
  colors: string[];
  target: 'fill' | 'text';
  lo: number;
  hi: number;
  mid?: number;
  /** the points were typed (Excel: number points), else the column's own min/max */
  typed: { min: boolean; mid: boolean; max: boolean };
}

/** The scale's low / middle / high numbers over the column's values. */
export function resolveScale(scale: ColorScale, values: number[]): ResolvedScale | undefined {
  const preset = SCALE_PRESETS[scale.preset];
  if (!preset) return undefined;
  const min = parseNumber(scale.min);
  const max = parseNumber(scale.max);
  const mid = parseNumber(scale.mid);
  let lo = min ?? Infinity;
  let hi = max ?? -Infinity;
  if (min === null || max === null) {
    for (const v of values) {
      if (min === null && v < lo) lo = v;
      if (max === null && v > hi) hi = v;
    }
  }
  if (!Number.isFinite(lo) || !Number.isFinite(hi)) return undefined;
  return {
    colors: preset.colors,
    target: scale.target ?? 'fill',
    lo,
    hi,
    mid: preset.colors.length === 3 ? (mid ?? (lo + hi) / 2) : undefined,
    typed: { min: min !== null, mid: mid !== null, max: max !== null },
  };
}

/** The colour of one number on the scale. */
export function scaleColor(s: ResolvedScale, v: number): string {
  const lerp = (a: string, b: string, t: number) => mixHex(a, b, Math.max(0, Math.min(1, t)));
  if (s.colors.length === 3 && s.mid !== undefined) {
    if (v <= s.mid) return lerp(s.colors[0], s.colors[1], s.mid === s.lo ? 1 : (v - s.lo) / (s.mid - s.lo));
    return lerp(s.colors[1], s.colors[2], s.hi === s.mid ? 0 : (v - s.mid) / (s.hi - s.mid));
  }
  return lerp(s.colors[0], s.colors[s.colors.length - 1], s.hi === s.lo ? 1 : (v - s.lo) / (s.hi - s.lo));
}

function mixHex(a: string, b: string, t: number): string {
  const p = (h: string) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
  const [x, y] = [p(a), p(b)];
  return '#' + x.map((v, i) => Math.round(v + (y[i] - v) * t).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** Text in a scale colour (text target): darkened so it reads on white. */
export function scaleTextColor(hex: string): string {
  return mixHex(hex, '#000000', 0.35);
}

export function describeScale(scale: ColorScale): string {
  const p = SCALE_PRESETS[scale.preset]?.label ?? scale.preset;
  const range = scale.min || scale.max ? `, ${scale.min || 'lowest'} to ${scale.max || 'highest'}` : '';
  return `${p}${range}${scale.target === 'text' ? ' (text)' : ''}`;
}

export const NUMBER_OPS: Array<[RuleOp, string]> = [
  ['lt', '<'],
  ['le', '≤'],
  ['gt', '>'],
  ['ge', '≥'],
  ['eq', '='],
  ['ne', '≠'],
  ['between', 'between'],
  ['blank', 'is blank'],
];
export const TEXT_OPS: Array<[RuleOp, string]> = [
  ['equals', 'equals'],
  ['notequals', 'does not equal'],
  ['contains', 'contains'],
  ['blank', 'is blank'],
];

/** Accepts what people type: "1,000", "-5.5", "$1,000", "(200)". */
export function parseNumber(text: string | undefined): number | null {
  if (text === undefined) return null;
  const t = text.trim();
  if (!t) return null;
  const negative = /^\(.*\)$/.test(t) || /^-|^[^\d]*-/.test(t);
  const n = Number(t.replace(/[^\d.]/g, ''));
  return Number.isFinite(n) && /\d/.test(t) ? (negative ? -n : n) : null;
}

export function matches(rule: CondRule, cell: Cell | null | undefined): boolean {
  const empty = !cell || cell.value === null || cell.text === '';
  if (rule.op === 'blank') return empty;
  if (empty) return false; // nothing else matches an empty cell (unlike Excel, where blank = 0)

  const text = cell.text.trim().toLowerCase();
  const wanted = rule.value.trim().toLowerCase();
  switch (rule.op) {
    case 'equals':
      return text === wanted;
    case 'notequals':
      return text !== wanted;
    case 'contains':
      return wanted !== '' && text.includes(wanted);
  }

  const v = typeof cell.value === 'number' ? cell.value : null;
  const a = parseNumber(rule.value);
  if (v === null || a === null) return false;
  switch (rule.op) {
    case 'lt':
      return v < a;
    case 'le':
      return v <= a;
    case 'gt':
      return v > a;
    case 'ge':
      return v >= a;
    case 'eq':
      return v === a;
    case 'ne':
      return v !== a;
    case 'between': {
      const b = parseNumber(rule.value2);
      if (b === null) return false;
      return v >= Math.min(a, b) && v <= Math.max(a, b);
    }
  }
  return false;
}

/** Style of a whole data row: the first matching "row" rule, columns left to right. */
export function rowStyle(columns: SheetColumn[], row: Cell[]): CellStyle | undefined {
  for (let i = 0; i < columns.length; i++) {
    const rule = columns[i].rules?.find((r) => r.scope === 'row' && matches(r, row[i]));
    if (rule) return STYLES[rule.style].style;
  }
  return undefined;
}

/**
 * Final style of one cell, strongest last: row style → "negatives in red" (beats a row's text
 * colour, keeps its fill) → the column's first matching "cell" rule. Totals pass row = undefined.
 */
export function cellStyle(column: SheetColumn, cell: Cell | null | undefined, row: CellStyle | undefined, negativeRed: boolean, opts: { scale?: boolean } = {}): CellStyle | undefined {
  const style: CellStyle = { ...row };
  // the colour scale (Excel draws its own: opts.scale false)
  if (column.scale && opts.scale !== false && typeof cell?.value === 'number') {
    const c = scaleColor(column.scale, cell.value);
    if (column.scale.target === 'text') style.color = scaleTextColor(c);
    else style.fill = c;
  }
  if (negativeRed && typeof cell?.value === 'number' && cell.value < 0) style.color = NEGATIVE_RED;
  const rule = column.rules?.find((r) => r.scope === 'cell' && matches(r, cell));
  if (rule) Object.assign(style, STYLES[rule.style].style);
  return style.color || style.fill || style.bold ? style : undefined;
}

/** Plain-language rule, for the dialog and the docs: "< 0 → Red text (cell)". */
export function describeRule(rule: CondRule): string {
  const op = [...NUMBER_OPS, ...TEXT_OPS].find(([o]) => o === rule.op)?.[1] ?? rule.op;
  const value = rule.op === 'blank' ? '' : rule.op === 'between' ? ` ${rule.value} and ${rule.value2 ?? ''}` : ` ${rule.value}`;
  return `${op}${value} → ${STYLES[rule.style].label} (${rule.scope})`;
}
