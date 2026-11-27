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
export function cellStyle(column: SheetColumn, cell: Cell | null | undefined, row: CellStyle | undefined, negativeRed: boolean): CellStyle | undefined {
  const style: CellStyle = { ...row };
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
