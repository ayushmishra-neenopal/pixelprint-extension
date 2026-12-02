// The report builder's layout, ready for the exporters: every placed visual's box on its page
// (points), what it shows, and the rows of a table that fit its box. Rows that don't fit continue
// on full-width pages right after that page ("(continued)"). One plan, used by PDF and PowerPoint
// (step 3: Word and Excel), so all formats split a long table the same way.

import type { LayoutBlock, ReportLayout, TextContent } from '../app/store';
import type { ChartModel } from '../charts/model';
import { blockBox, pageGeometry, readingOrder, type PageGeometry } from '../builder/model';
import type { SheetData } from '../tableau/sheets';
import type { PdfOptions } from './pdf';

/** A block's heading line, in points (the builder draws the same). */
export const HEAD_PT = 15;
/** A table row, in points (7.5 pt text on one line). */
export const ROW_PT = 14;
/** A table's column header: up to two lines. */
export const HEADER_PT = 23;
/** The space kept around every placed visual (half on each side), so neighbours never touch. */
export const GAP_PT = 8;

/** A block's box inside its grid cells (the gap taken off). */
export const inset = (b: Box): Box => ({ x: b.x + GAP_PT / 2, y: b.y + GAP_PT / 2, width: b.width - GAP_PT, height: b.height - GAP_PT });

/** A text cut to what fits a column of `width` points at `fontSize` (one line), with "…". */
export function fitText(text: string, width: number, fontSize: number): string {
  const max = Math.max(3, Math.floor(width / (fontSize * 0.52)));
  return text.length <= max ? text : `${text.slice(0, max - 1).trimEnd()}…`;
}

export interface Box {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface PlacedItem {
  box: Box; // on the page, in points
  title: string;
  continued: boolean; // a table's rows carried over from the page before
  /** table: its columns and only the rows on this page; chart: the chart (placement 'only') */
  kind: 'table' | 'chart' | 'note' | 'text';
  /** kind 'text': a text box's words */
  text?: TextContent;
  data: SheetData;
  note?: string; // kind 'note': why nothing is drawn
  /** table: rows before this page, and the table's total, for "rows 41–80 of 120" */
  rowsFrom?: number;
  rowsTotal?: number;
  /** table: every row (Excel writes them all, at the block's place) */
  full?: SheetData;
}

export interface PlacedPage {
  items: PlacedItem[];
}

export interface PlacedPlan {
  geometry: PageGeometry;
  pages: PlacedPage[];
}

/** What the exporter read for a block: its data with columns applied and its chart (per "show as"), and its heading. */
export interface PlacedSource {
  title: string;
  data: SheetData | undefined; // undefined: the visual couldn't be read (gone, or no dashboard picture)
  problem?: string;
}

/** How many table rows fit a box (one line each, under the heading and the column header). */
export const rowsThatFit = (height: number): number => Math.max(1, Math.floor((height - HEAD_PT - HEADER_PT - 2) / ROW_PT));

/** Pages, boxes and table slices for a layout; `sources` is keyed by block id. */
export function planPlaced(layout: ReportLayout, page: PdfOptions, sources: Map<string, PlacedSource>): PlacedPlan {
  const geometry = pageGeometry(page.pageSize, page.orientation);
  const full: Box = inset({ ...geometry.usable });
  const pages: PlacedPage[] = [];
  layout.pages.forEach((p) => {
    const here: PlacedItem[] = [];
    const carry: Array<{ title: string; data: SheetData; from: number }> = [];
    const blocks = [...p.blocks].sort((a, b) => a.row - b.row || a.col - b.col);
    for (const block of blocks) {
      const box = inset(blockBox(block, geometry));
      if (block.source.kind === 'text') {
        // a text box: its words, as typed (an empty one is left out)
        if (block.text?.paragraphs.some((p) => p.runs.some((r) => r.text.trim()))) here.push({ box, title: '', continued: false, kind: 'text', data: emptyData('Text box'), text: block.text });
        continue;
      }
      const src = sources.get(block.id);
      const title = src?.title ?? '';
      if (!src?.data) {
        here.push({ box, title, continued: false, kind: 'note', data: emptyData(title), note: src?.problem ?? "This visual couldn't be read." });
        continue;
      }
      const data = src.data;
      if (isDrawnChart(data)) {
        here.push({ box, title, continued: false, kind: 'chart', data });
        continue;
      }
      // a table (also a chart that couldn't be built: its rows, as the other exports do)
      const fit = rowsThatFit(box.height);
      const table = { ...data, chart: undefined };
      here.push({ box, title, continued: false, kind: 'table', data: { ...table, rows: data.rows.slice(0, fit) }, rowsFrom: 0, rowsTotal: data.rows.length, full: table });
      if (data.rows.length > fit) carry.push({ title, data, from: fit });
    }
    pages.push({ items: here });
    // the rows that didn't fit: full-width pages right after this one
    for (const c of carry) {
      const fit = rowsThatFit(full.height);
      for (let from = c.from; from < c.data.rows.length; from += fit) {
        pages.push({
          items: [{ box: full, title: c.title, continued: true, kind: 'table', data: { ...c.data, chart: undefined, rows: c.data.rows.slice(from, from + fit) }, rowsFrom: from, rowsTotal: c.data.rows.length }],
        });
      }
    }
  });
  return { geometry, pages };
}

/** Whether a block's data is a chart the exports can draw (an editable chart, a picture or a Tableau cross table). */
export const isDrawnChart = (d: SheetData): boolean => !!d.chart && (!!d.chart.model || !!d.chart.picture || !!d.chart.table);

const emptyData = (title: string): SheetData => ({ sheet: title, columns: [], rows: [], totalRows: 0, isComplete: true });

/** Every placed chart model with the box it fills, for drawing it (PDF) or its picture fallback (Office). */
export function placedCharts(plan: PlacedPlan): Array<{ model: ChartModel; item: PlacedItem }> {
  return plan.pages.flatMap((p) => p.items.flatMap((item) => (item.kind === 'chart' && item.data.chart?.model ? [{ model: item.data.chart.model, item }] : [])));
}

/** The blocks of a layout in reading order with their ids (what the exporter reads, once each). */
export const placedBlocks = (layout: ReportLayout): LayoutBlock[] => readingOrder(layout).map((r) => r.block);

/**
 * The PDF draws charts as SVG at their box's size (ECharts measures text here, not in the PDF
 * worker): fills chart.svg / width / height of every placed chart.
 */
export async function drawPlacedCharts(plan: PlacedPlan): Promise<void> {
  const charts = placedCharts(plan);
  if (!charts.length) return;
  const { chartSvg, PDF_CHART_FONT_SIZE } = await import('../charts/render');
  for (const { model, item } of charts) {
    const height = item.box.height - HEAD_PT - 4;
    const plot = Math.max(110, Math.round(height - (model.caption ? 44 : 34)));
    try {
      const { svg, width, height: h } = chartSvg({ ...model, height: plot }, { width: Math.round(item.box.width), fontSize: PDF_CHART_FONT_SIZE, maxHeight: Math.round(height) });
      item.data = { ...item.data, chart: { ...item.data.chart!, svg, width, height: h } };
    } catch (err) {
      item.data = { ...item.data, chart: { ...item.data.chart!, model: undefined, problem: `the chart couldn't be drawn: ${err instanceof Error ? err.message : String(err)}` } };
    }
  }
}
