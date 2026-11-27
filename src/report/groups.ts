import { formatNumberLike, inferNumberStyle } from './columns';
import { presetText } from './formats';
import type { Cell, SheetColumn, SheetData } from '../tableau/sheets';

// Phase 5a: group a sheet's rows by one column and compute subtotals / a grand total.
// ≈ a Power BI paginated report's row group with a group footer, or Excel's Data → Subtotal.
// Rows keep Tableau's order; groups appear in the order their first row appears.

export type TotalKind = NonNullable<SheetColumn['total']>;

export interface RowGroup {
  key: Cell | null; // the grouping value (null when the sheet isn't grouped)
  rows: Cell[][];
  totals: Array<Cell | null>; // one per column; null = no total for that column
}

export interface GroupedSheet {
  columns: SheetColumn[]; // table columns (the grouping column removed)
  groupColumn?: SheetColumn;
  groups: RowGroup[];
  grand: Array<Cell | null> | null; // null = no grand total row
  hasTotals: boolean;
  pageBreakPerGroup: boolean;
}

export const TOTAL_LABEL: Record<TotalKind, string> = { sum: 'Total', avg: 'Average', min: 'Minimum', max: 'Maximum', count: 'Count' };
const TOTAL_SHORT: Record<TotalKind, string> = { sum: '', avg: 'Avg', min: 'Min', max: 'Max', count: 'Count' };

/**
 * Words for a total row. One kind on the row → the row label says it ("Average USD").
 * Mixed kinds → label "Total USD" and every non-sum value carries its kind ("Avg 36,758.92").
 */
export function totalWording(g: GroupedSheet): { word: string; prefix: (i: number) => string } {
  const kinds = [...new Set(g.columns.map((c) => c.total).filter((k): k is TotalKind => !!k))];
  if (kinds.length <= 1) return { word: TOTAL_LABEL[kinds[0] ?? 'sum'], prefix: () => '' };
  return { word: 'Total', prefix: (i) => (g.columns[i]?.total ? TOTAL_SHORT[g.columns[i].total!] : '') };
}

export function groupSheet(data: SheetData): GroupedSheet {
  const groupIdx = data.columns.findIndex((c) => c.group);
  const keep = data.columns.map((_, i) => i).filter((i) => i !== groupIdx);
  const columns = keep.map((i) => data.columns[i]);
  const hasTotals = columns.some((c) => c.total);
  // Totals are written the way Tableau writes the column (auto) or in the column's preset.
  const writers = keep.map((i) => totalWriter(data, i));

  const byKey = new Map<string, RowGroup>();
  const groups: RowGroup[] = [];
  for (const row of data.rows) {
    const key = groupIdx >= 0 ? row[groupIdx] : null;
    const id = key ? key.text : '';
    let g = byKey.get(id);
    if (!g) {
      g = { key, rows: [], totals: [] };
      byKey.set(id, g);
      groups.push(g);
    }
    g.rows.push(keep.map((i) => row[i]));
  }
  if (groups.length === 0) groups.push({ key: null, rows: [], totals: [] });

  const totalsOf = (rows: Cell[][]) => columns.map((c, i) => (c.total ? aggregate(c.total, rows.map((r) => r[i]?.value), writers[i]) : null));
  for (const g of groups) g.totals = hasTotals ? totalsOf(g.rows) : columns.map(() => null);

  const grandWanted = hasTotals && (data.layout?.grandTotal ?? true) && (groupIdx >= 0 ? groups.length > 1 : true);
  return {
    columns,
    groupColumn: groupIdx >= 0 ? data.columns[groupIdx] : undefined,
    groups,
    grand: grandWanted ? totalsOf(groups.flatMap((g) => g.rows)) : null,
    hasTotals,
    pageBreakPerGroup: groupIdx >= 0 && !!data.layout?.pageBreakPerGroup,
  };
}

function aggregate(kind: TotalKind, values: unknown[], write: (v: number) => string): Cell {
  const nums = values.filter((v): v is number => typeof v === 'number' && Number.isFinite(v));
  if (kind === 'count') return { text: nums.length.toLocaleString('en-US'), value: nums.length };
  if (nums.length === 0) return { text: '', value: null };
  const sum = nums.reduce((a, b) => a + b, 0);
  const value = kind === 'sum' ? sum : kind === 'avg' ? sum / nums.length : kind === 'min' ? Math.min(...nums) : Math.max(...nums);
  return { text: write(value), value };
}

function totalWriter(data: SheetData, i: number): (v: number) => string {
  const col = data.columns[i];
  if (col.preset && col.preset !== 'auto') return (v) => presetText(col.preset!, col.symbol ?? '$', v) ?? String(v);
  const texts = data.rows
    .map((r) => r[i])
    .filter((c) => c && typeof c.value === 'number' && c.text)
    .slice(0, 50)
    .map((c) => c.text);
  const style = inferNumberStyle(texts, col.dataType === 'int');
  return (v) => formatNumberLike(style, v);
}

/** The label for a total row, e.g. "Total USD" / "Grand total", placed in the first column without a total. */
export function totalLabelColumn(g: GroupedSheet): number {
  return g.columns.findIndex((c) => !c.total);
}
