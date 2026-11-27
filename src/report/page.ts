import type { PdfOptions } from '../export/pdf';
import { filtersForSheet, type ReportContext } from './context';

// The PDF's page geometry, shared by the PDF (src/export/pdf.ts), the Proof tab and the
// chart renderer (5c), so a chart drawn in the panel is exactly as wide as the page's text.

export const MARGIN = { left: 36, right: 36, top: 64, bottom: 48 }; // points (72 pt = 1 inch)
export const PAGE_POINTS: Record<PdfOptions['pageSize'], [number, number]> = {
  A4: [595.28, 841.89],
  LETTER: [612, 792],
  LEGAL: [612, 1008],
};

export interface PageLayout {
  landscape: boolean;
  width: number; // points
  height: number;
  usableWidth: number; // between the margins
}

/**
 * 5c: height left for a chart on a sheet's first page, under the title, sheet name, date line,
 * "Filters applied" and "Parameters" (as src/export/pdf.ts draws them; Roboto lines are
 * ≈ 1.17 × the font size). A little generous on purpose: a chart that doesn't fit moves to
 * the next page and leaves the first one almost empty.
 */
export function chartRoomOnFirstPage(layout: PageLayout, head: { subtitle: boolean; filters: string[]; parameters: string[] }): number {
  const line = (size: number) => size * 1.17;
  const textWidth = layout.usableWidth * 0.7; // the value column of the filter table
  const kvRows = (values: string[]) => values.reduce((h, v) => h + line(8) * Math.max(1, Math.ceil((v.length * 8 * 0.5) / textWidth)) + 4.5, 0);
  const block = (values: string[]) => line(9) + 13 + (values.length ? kvRows(values) : line(8));
  const head_ =
    line(16) + // report title
    (head.subtitle ? line(10) + 2 : 0) +
    line(12) + 4 + // sheet name
    line(8) + // "Generated … rows"
    block(head.filters) +
    (head.parameters.length ? block(head.parameters) : 0) +
    line(9) + 4; // the gap before the content
  return layout.height - MARGIN.top - MARGIN.bottom - head_ - 12;
}

/** chartRoomOnFirstPage for one sheet of a report, from what its heading will list. */
export function sheetChartRoom(layout: PageLayout, ctx: ReportContext, sheet: string): number {
  return chartRoomOnFirstPage(layout, {
    subtitle: !!ctx.subtitle,
    filters: filtersForSheet(ctx, sheet).map((f) => `${f.field} ${f.description}`),
    parameters: ctx.parameters.map((p) => `${p.name} ${p.value}`),
  });
}

/**
 * "auto" turns the page when a printed table has more than 6 columns. A sheet printed as a
 * chart only (5c) has no table, so its columns don't count.
 */
export function pageLayout(options: PdfOptions, sheets: Array<{ columns: unknown[]; chart?: { placement: string; model?: unknown } }>): PageLayout {
  const tableCols = sheets.filter((s) => !(s.chart?.placement === 'only' && s.chart.model)).map((s) => s.columns.length);
  const maxCols = Math.max(1, ...tableCols);
  const landscape = options.orientation === 'landscape' || (options.orientation === 'auto' && maxCols > 6);
  const [w, h] = PAGE_POINTS[options.pageSize];
  const width = landscape ? h : w;
  const height = landscape ? w : h;
  return { landscape, width, height, usableWidth: width - MARGIN.left - MARGIN.right };
}
