import { cleanColumnName } from './columns';
import { cellStyle, rowStyle, type CellStyle } from './conditional';
import { filtersForSheet, NO_FILTERS_TEXT, type ReportContext } from './context';
import { groupSheet, totalLabelColumn, totalWording } from './groups';
import { restyleNumber } from './template';
import type { Cell, SheetData } from '../tableau/sheets';

// Phase 5e: one sheet, fully prepared for a "text" output (Word, PowerPoint): grouping and
// totals (5a), rule colours (5b) and the negative-number style already applied, so each
// output only lays things out. Same decisions as the PDF (src/export/pdf.ts).

export interface ModelCell {
  text: string;
  align: 'left' | 'right';
  style?: CellStyle; // colour / fill / bold from rules or red negatives
  doubleUnderline?: boolean; // 6f: accounting double underline (numbers of the final total)
  value?: Cell['value']; // the raw value (Excel writes numbers and dates as such)
}

/** Negatives in the template's style and (6f) zeros as "–", on every cell's text. */
export function styleNumbers(data: SheetData, ctx: ReportContext): SheetData {
  if (ctx.negatives === 'tableau' && !ctx.zeroDash) return data;
  return { ...data, rows: data.rows.map((r) => r.map((c) => ({ ...c, text: restyleNumber(c.text, c.value, ctx.negatives, ctx.zeroDash) }))) };
}

export interface ModelGroup {
  band?: { label: string; value: string; rows: number }; // undefined when the sheet isn't grouped
  rows: ModelCell[][];
  total?: ModelCell[]; // subtotal row, bold, label in the first column without a total
}

export interface SheetModel {
  title: string; // sheet title in the report
  headers: string[];
  numeric: boolean[]; // right-aligned, never wrapped
  longest: number[]; // longest text per column (header word or any value), for widths
  groups: ModelGroup[];
  grand?: ModelCell[];
  pageBreakPerGroup: boolean;
  rowCount: number;
  filters: Array<{ field: string; value: string; muted: boolean }>;
  noFiltersText: string;
}

export function buildSheetModel(data: SheetData, ctx: ReportContext): SheetModel {
  // negative style (and 6f zero dash) on Tableau's text first, so rules and widths see the final text
  const styled = styleNumbers(data, ctx);
  const g = groupSheet(styled);
  const negativeRed = !!ctx.negativeRed;
  const headers = g.columns.map((c) => c.label ?? cleanColumnName(c.name));
  const allRows = g.groups.flatMap((grp) => grp.rows);
  const numeric = g.columns.map((c, i) => !!c.total || allRows.some((r) => typeof r[i]?.value === 'number'));
  const align = (i: number): ModelCell['align'] => (numeric[i] ? 'right' : 'left');

  const dataRow = (row: Cell[]): ModelCell[] => {
    const rs = rowStyle(g.columns, row);
    return row.map((cell, i) => ({ text: cell?.text ?? '', align: align(i), style: cellStyle(g.columns[i], cell, rs, negativeRed), value: cell?.value ?? null }));
  };
  const wording = totalWording(g);
  const labelCol = totalLabelColumn(g);
  // 6f: the FINAL total (the grand total; each group's total when there is none) gets the
  // accountant's double underline under its numbers
  const totalRow = (cells: Array<Cell | null>, label: string, final: boolean): ModelCell[] =>
    cells.map((cell, i) => {
      if (i === labelCol) return { text: label, align: 'left', style: { bold: true } };
      const restyled = cell ? { ...cell, text: restyleNumber(cell.text, cell.value, ctx.negatives, ctx.zeroDash) } : null;
      const text = restyled?.text ? [wording.prefix(i), restyled.text].filter(Boolean).join(' ') : '';
      return {
        text,
        align: align(i),
        style: { bold: true, ...cellStyle(g.columns[i], restyled, undefined, negativeRed, { scale: false }) },
        value: restyled?.value ?? null,
        ...(final && ctx.accountingTotals && text ? { doubleUnderline: true } : {}),
      };
    });

  const groupLabel = g.groupColumn ? (g.groupColumn.label ?? cleanColumnName(g.groupColumn.name)) : '';
  const groups: ModelGroup[] = g.groups.map((grp) => {
    const value = grp.key?.text || '(blank)';
    return {
      band: g.groupColumn ? { label: groupLabel, value, rows: grp.rows.length } : undefined,
      rows: grp.rows.map(dataRow),
      total: g.hasTotals && g.groupColumn ? totalRow(grp.totals, `${wording.word} ${value}`, !g.grand) : undefined,
    };
  });
  const grand = g.grand ? totalRow(g.grand, `Grand ${wording.word.toLowerCase()}`, true) : undefined;

  const texts = [...groups.flatMap((x) => [...x.rows, ...(x.total ? [x.total] : [])]), ...(grand ? [grand] : [])];
  const longest = headers.map((h, i) =>
    Math.max(4, ...h.split(/\s+/).map((w) => w.length), ...texts.map((r) => r[i]?.text.length ?? 0)),
  );

  return {
    title: data.displayName ?? data.sheet,
    headers,
    numeric,
    longest,
    groups,
    grand,
    pageBreakPerGroup: g.pageBreakPerGroup,
    rowCount: data.rows.length,
    filters: filtersForSheet(ctx, data.sheet).map((f) => ({ field: f.field.replace(/^\.+/, ''), value: f.description, muted: f.isAll })),
    noFiltersText: NO_FILTERS_TEXT,
  };
}

// ---------- Phase 5f: Form layout (one label/value block per row) ----------

export interface FormField {
  label: string;
  text: string;
  style?: CellStyle;
  numeric: boolean;
}

export interface FormRecord {
  title?: string; // value of the record-title column, if one is set
  titleStyle?: CellStyle; // the record's row-rule style (5b), used for the heading
  fields: FormField[];
}

export interface FormModel {
  title: string; // sheet title in the report
  perLine: 1 | 2 | 3;
  pageBreak: boolean; // one record per page / slide
  groups: Array<{ band?: { label: string; value: string; rows: number }; records: FormRecord[] }>;
  recordCount: number;
  filters: SheetModel['filters'];
  noFiltersText: string;
}

/** Same grouping (5a), rules (5b) and negative style as tables; totals don't apply to forms. */
export function buildFormModel(data: SheetData, ctx: ReportContext): FormModel {
  const styled = styleNumbers(data, ctx);
  const g = groupSheet(styled); // removes the group column; totals are ignored here
  const negativeRed = !!ctx.negativeRed;
  const titleIdx = g.columns.findIndex((c) => c.recordTitle);
  const label = (i: number) => g.columns[i].label ?? cleanColumnName(g.columns[i].name);
  const isNumeric = g.columns.map((_, i) => g.groups.some((grp) => grp.rows.some((r) => typeof r[i]?.value === 'number')));
  const groupLabel = g.groupColumn ? (g.groupColumn.label ?? cleanColumnName(g.groupColumn.name)) : '';

  return {
    title: data.displayName ?? data.sheet,
    perLine: data.layout?.form?.perLine ?? 2,
    pageBreak: !!data.layout?.form?.pageBreak,
    groups: g.groups.map((grp) => ({
      band: g.groupColumn ? { label: groupLabel, value: grp.key?.text || '(blank)', rows: grp.rows.length } : undefined,
      records: grp.rows.map((row) => {
        const rs = rowStyle(g.columns, row);
        return {
          title: titleIdx >= 0 ? row[titleIdx]?.text || '(blank)' : undefined,
          titleStyle: rs,
          fields: row
            .map((cell, i) => ({ i, cell }))
            .filter(({ i }) => i !== titleIdx)
            .map(({ i, cell }) => ({ label: label(i), text: cell?.text ?? '', style: cellStyle(g.columns[i], cell, rs, negativeRed), numeric: isNumeric[i] }))
            // empty values are noise on a card (e.g. a chart sheet's other mark layer): left out
            .filter((f) => f.text !== ''),
        };
      }),
    })),
    recordCount: data.rows.length,
    filters: filtersForSheet(ctx, data.sheet).map((f) => ({ field: f.field.replace(/^\.+/, ''), value: f.description, muted: f.isAll })),
    noFiltersText: NO_FILTERS_TEXT,
  };
}

/** Fields laid out as lines of `perLine` label/value pairs. */
export function formLines(fields: FormField[], perLine: number): FormField[][] {
  const lines: FormField[][] = [];
  for (let i = 0; i < fields.length; i += perLine) lines.push(fields.slice(i, i + perLine));
  return lines;
}

/** Share a width between columns by content length (numbers keep theirs; text shares the rest). */
export function shareWidths(model: SheetModel, total: number, minEach: number): number[] {
  const wanted = model.longest.map((n) => Math.min(48, n) + 2);
  const sum = wanted.reduce((a, b) => a + b, 0);
  const raw = wanted.map((w) => Math.max(minEach, (w / sum) * total));
  const scale = total / raw.reduce((a, b) => a + b, 0);
  return raw.map((w) => Math.floor(w * scale));
}
