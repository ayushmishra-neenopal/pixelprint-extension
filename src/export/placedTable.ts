// A placed table as LINES, the same for the builder and every export: group bands, data rows,
// group totals and the grand total (Table layout), or each record's heading and its
// "Label: value" pairs (Form layout). Every line is one row high, so a table splits over pages
// the same way everywhere. The numbers' style, rules, colour scales and totals come from the
// shared report model (src/report/model.ts), as in the classic exports.

import type { ReportContext } from '../report/context';
import type { CellStyle } from '../report/conditional';
import { buildFormModel, buildSheetModel, formLines, type ModelCell } from '../report/model';
import type { SheetData } from '../tableau/sheets';
import { cleanTableStyle, tableMetrics, type TableMetrics, type TableStyle } from '../report/tableStyle';

export type GridLine =
  /** a group's band across the table: "Currency: EUR (12 rows)"; `first`: the first group */
  | { kind: 'band'; text: string; first: boolean }
  /** a Form record's heading across the table; `n`: the record's number (1-based) */
  | { kind: 'title'; text: string; style?: CellStyle; n: number }
  /** cells: a data row (`n`: its number), a group total, the grand total, or a Form line of label/value pairs */
  | { kind: 'cells'; role: 'row' | 'total' | 'grand' | 'pair'; cells: GridCell[]; stripe: boolean; n?: number; recordStart?: boolean };

export interface GridCell extends ModelCell {
  /** a Form label (muted, bold) */
  label?: boolean;
}

export interface TableGrid {
  /** column headers; absent for a Form (its labels are on every line) */
  headers?: string[];
  numeric: boolean[];
  /** relative column widths (by their longest text) */
  weights: number[];
  lines: GridLine[];
  /** data rows (Table) or records (Form) */
  count: number;
  /** a new page for each group (Table) or each record (Form) */
  breakEach: 'group' | 'record' | undefined;
  form: boolean;
  /** the table's own look (builder: Table style); absent: the report's */
  style?: TableStyle;
  /** its sizes (text size, row and header heights): every format splits it into pages with these */
  metrics: TableMetrics;
}

/** A sheet's data (columns applied) as lines. */
export function tableGrid(data: SheetData, ctx: ReportContext): TableGrid {
  const style = cleanTableStyle(data.layout?.style);
  const grid = data.layout?.form ? formGrid(data, ctx) : rowsGrid(data, ctx);
  return { ...grid, ...(style ? { style } : {}), metrics: tableMetrics(style) };
}

function rowsGrid(data: SheetData, ctx: ReportContext): Omit<TableGrid, 'metrics'> {
  const m = buildSheetModel(data, ctx);
  const lines: GridLine[] = [];
  let n = 0;
  m.groups.forEach((g, gi) => {
    if (g.band) lines.push({ kind: 'band', text: `${g.band.label}: ${g.band.value}  (${enUS(g.band.rows)} row${g.band.rows === 1 ? '' : 's'})`, first: gi === 0 });
    g.rows.forEach((cells, i) => lines.push({ kind: 'cells', role: 'row', cells, stripe: i % 2 === 1, n: ++n }));
    if (g.total) lines.push({ kind: 'cells', role: 'total', cells: g.total, stripe: false });
  });
  if (m.grand) lines.push({ kind: 'cells', role: 'grand', cells: m.grand, stripe: false });
  return {
    headers: m.headers,
    numeric: m.numeric,
    weights: m.longest.map((x) => Math.min(40, x) + 2),
    lines,
    count: n,
    breakEach: m.pageBreakPerGroup ? 'group' : undefined,
    form: false,
  };
}

function formGrid(data: SheetData, ctx: ReportContext): Omit<TableGrid, 'metrics'> {
  const m = buildFormModel(data, ctx);
  const per = m.perLine;
  const lines: GridLine[] = [];
  let n = 0;
  let longestLabel = 4;
  let longestValue = 4;
  m.groups.forEach((g, gi) => {
    if (g.band) lines.push({ kind: 'band', text: `${g.band.label}: ${g.band.value}  (${enUS(g.band.rows)} record${g.band.rows === 1 ? '' : 's'})`, first: gi === 0 });
    for (const r of g.records) {
      n++;
      if (r.title !== undefined) lines.push({ kind: 'title', text: r.title, style: r.titleStyle, n });
      formLines(r.fields, per).forEach((pairs, li) => {
        const cells: GridCell[] = [];
        for (let k = 0; k < per; k++) {
          const f = pairs[k];
          cells.push({ text: f ? f.label : '', align: 'left', label: true, style: { bold: true } });
          cells.push({ text: f?.text ?? '', align: f?.numeric ? 'right' : 'left', style: f?.style });
          if (f) {
            longestLabel = Math.max(longestLabel, f.label.length);
            longestValue = Math.max(longestValue, f.text.length);
          }
        }
        lines.push({ kind: 'cells', role: 'pair', cells, stripe: false, ...(r.title === undefined && li === 0 ? { n, recordStart: true } : {}) });
      });
    }
  });
  const weights = Array.from({ length: per * 2 }, (_, i) => (i % 2 === 0 ? Math.min(24, longestLabel) + 2 : Math.min(36, longestValue) + 2));
  return { numeric: weights.map(() => false), weights, lines, count: n, breakEach: m.pageBreak ? 'record' : undefined, form: true };
}

/** Where a record starts (Form): its heading, or its first line of pairs. */
const startsRecord = (l: GridLine) => l.kind === 'title' || (l.kind === 'cells' && !!l.recordStart);

/**
 * The lines split into pages: `first` lines fit the visual's own box, `next` each page after it.
 * A group (or record) starts a new page when asked; a band or record heading never ends a page
 * alone; a Form record isn't split when a fresh page would hold it whole.
 */
export function paginate(grid: TableGrid, first: number, next: number): Array<{ from: number; to: number }> {
  const out: Array<{ from: number; to: number }> = [];
  const lines = grid.lines;
  let from = 0;
  let cap = Math.max(1, first);
  let i = 0;
  const close = (to: number) => {
    out.push({ from, to });
    from = to;
    cap = Math.max(1, next);
  };
  while (i < lines.length) {
    const l = lines[i];
    const used = i - from;
    // a new group / record on its own page
    if (used > 0 && ((grid.breakEach === 'group' && l.kind === 'band') || (grid.breakEach === 'record' && startsRecord(l) && !(i > 0 && lines[i - 1].kind === 'band')))) {
      close(i);
      continue;
    }
    // a Form record kept whole: from its start to the next record / band
    if (grid.form && startsRecord(l) && used > 0) {
      let end = i + 1;
      while (end < lines.length && !startsRecord(lines[end]) && lines[end].kind !== 'band') end++;
      const size = end - i;
      if (used + size > cap && size <= next) {
        close(i);
        continue;
      }
    }
    if (used >= cap) {
      // a band / heading left at the bottom of a page goes over with what it heads
      let to = i;
      while (to - 1 > from && (lines[to - 1].kind === 'band' || lines[to - 1].kind === 'title')) to--;
      // a total never starts a page alone: the last row (and a total before a grand total) goes with it
      const isTotal = (l: GridLine | undefined) => l?.kind === 'cells' && (l.role === 'total' || l.role === 'grand');
      while (to - 1 > from && isTotal(lines[to]) && isTotal(lines[to - 1])) to--;
      if (to - 1 > from && isTotal(lines[to]) && lines[to - 1].kind === 'cells') to--;
      close(to);
      i = to;
      continue;
    }
    i++;
  }
  if (from < lines.length || !out.length) out.push({ from, to: lines.length });
  return out;
}

/** "rows 41–80 of 120" for the lines a page shows ('' when it shows the whole table). */
export function rowsLabel(grid: TableGrid, from: number, to: number): string {
  if (from === 0 && to >= grid.lines.length) return '';
  const ns = grid.lines.slice(from, to).flatMap((l) => ('n' in l && l.n ? [l.n] : []));
  const word = grid.form ? 'records' : 'rows';
  if (!ns.length) return `${word} of ${enUS(grid.count)}`;
  return `${word} ${enUS(Math.min(...ns))}–${enUS(Math.max(...ns))} of ${enUS(grid.count)}`;
}

// toLocaleString('en-US') builds a formatter on every call; this runs for every automatic page
// on each redraw, so one formatter (same locale, no options: the same text) is kept instead.
let enUSFormat: Intl.NumberFormat | undefined;
const enUS = (n: number) => (enUSFormat ??= new Intl.NumberFormat('en-US')).format(n);

/** Column widths sharing `total` by the columns' weights (none narrower than `min`). */
export function gridWidths(grid: TableGrid, total: number, min = 18): number[] {
  const sum = grid.weights.reduce((a, b) => a + b, 0) || 1;
  const raw = grid.weights.map((w) => Math.max(min, (w / sum) * total));
  const k = total / raw.reduce((a, b) => a + b, 0);
  return raw.map((w) => w * k);
}

/** The groups' bands and the page each starts on (for a contents that lists groups). */
export function bandStarts(grid: TableGrid, pages: Array<{ from: number; to: number }>): Array<{ text: string; page: number }> {
  const out: Array<{ text: string; page: number }> = [];
  pages.forEach((p, pi) => {
    for (let i = p.from; i < p.to; i++) {
      const l = grid.lines[i];
      if (l.kind === 'band') out.push({ text: l.text.replace(/\s+\(\d[\d,]* (rows?|records?)\)$/, ''), page: pi });
    }
  });
  return out;
}
