// The report builder's layout, ready for the exporters: every placed visual's box on its page
// (points), what it shows, and the rows of a table that fit its box. Rows that don't fit continue
// on pages right after that page, in the same column as the visual (its width, the page's height) ("(continued)"). One plan, used by PDF and PowerPoint
// (step 3: Word and Excel), so all formats split a long table the same way.

import type { LayoutBlock, LayoutPage, ReportLayout, TextContent } from '../app/store';
import type { ChartModel } from '../charts/model';
import { blockBox, pageGeometry, readingOrder, type PageGeometry } from '../builder/model';
import type { SheetData } from '../tableau/sheets';
import type { PdfOptions } from './pdf';
import type { ReportContext } from '../report/context';
import { bandStarts, paginate, rowsLabel, tableGrid, type TableGrid } from './placedTable';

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
  /** table: its lines (bands, rows, totals; a Form's records) and the ones on this page */
  grid?: TableGrid;
  lineFrom?: number;
  lineTo?: number;
  /** table: "rows 41–80 of 120" when the page shows part of it ('' for all of it) */
  rowsText?: string;
  /** table: every row (Excel writes them all, at the block's place) */
  full?: SheetData;
  /** table: its groups and the page (index in the plan) each starts on, for the contents */
  groups?: Array<{ text: string; page: number }>;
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

/** How many table lines fit a box: a Form has no column header. */
export const linesThatFit = (height: number, header: boolean): number => (header ? rowsThatFit(height) : Math.max(1, Math.floor((height - HEAD_PT - 2) / ROW_PT)));

/** Pages, boxes and table slices for a layout; `sources` is keyed by block id. */
export function planPlaced(layout: ReportLayout, page: PdfOptions, sources: Map<string, PlacedSource>, ctx: ReportContext): PlacedPlan {
  const geometry = pageGeometry(page.pageSize, page.orientation);
  const full: Box = inset({ ...geometry.usable });
  const pages: PlacedPage[] = [];
  type Carry = { block: string; item: PlacedItem; slices: Array<{ from: number; to: number }>; box: Box };
  // pages a table continues on that have the person's own visuals beside it
  const conts = new Map<string, LayoutPage>();
  for (const p of layout.pages) if (p.continues) conts.set(`${p.continues.block}|${p.continues.part}`, p);
  const used = new Set<LayoutPage>();

  /** A page's visuals as items, and its tables that run on past their box. */
  const itemsOf = (list: LayoutBlock[]): { here: PlacedItem[]; carry: Carry[] } => {
    const here: PlacedItem[] = [];
    const carry: Carry[] = [];
    for (const block of [...list].sort((a, b) => a.row - b.row || a.col - b.col)) {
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
      // a table (also a chart that couldn't be built: its rows, as the other exports do), as lines:
      // group bands, rows, totals (or a Form's records), split where the box and the pages end
      const table = { ...data, chart: undefined };
      const grid = tableGrid(table, ctx);
      const header = !grid.form;
      const slices = paginate(grid, linesThatFit(box.height, header), linesThatFit(full.height, header));
      const item: PlacedItem = { box, title, continued: false, kind: 'table', data: table, grid, lineFrom: slices[0].from, lineTo: slices[0].to, rowsText: rowsLabel(grid, slices[0].from, slices[0].to), full: table };
      here.push(item);
      carry.push({ block: block.id, item, slices, box });
    }
    return { here, carry };
  };

  /**
   * A page, then the pages its long tables continue on: each the table as wide as the visual and
   * where it was across the page, top to bottom, with the visuals the person put beside it.
   */
  const emit = (here: PlacedItem[], carry: Carry[]) => {
    const at = pages.length;
    pages.push({ items: here });
    for (const c of carry) {
      const box: Box = { x: c.box.x, width: c.box.width, y: full.y, height: full.height };
      const pageOf = [at];
      c.slices.slice(1).forEach((sl, k) => {
        const cont: PlacedItem = { ...c.item, box, continued: true, lineFrom: sl.from, lineTo: sl.to, rowsText: rowsLabel(c.item.grid!, sl.from, sl.to), groups: undefined };
        pageOf.push(pages.length);
        const own = conts.get(`${c.block}|${k + 1}`);
        if (!own) return void pages.push({ items: [cont] });
        used.add(own);
        const o = itemsOf(own.blocks);
        emit([cont, ...o.here], o.carry);
      });
      // the groups' pages
      c.item.groups = bandStarts(c.item.grid!, c.slices).map((g) => ({ ...g, page: pageOf[g.page] ?? at }));
      // pages set up beside rows that no longer reach them (fewer rows now): their visuals, on pages of their own
      for (let k = c.slices.length; conts.has(`${c.block}|${k}`); k++) {
        const own = conts.get(`${c.block}|${k}`)!;
        used.add(own);
        const o = itemsOf(own.blocks);
        emit(o.here, o.carry);
      }
    }
  };

  for (const p of layout.pages) {
    if (p.continues) continue; // with its table
    const o = itemsOf(p.blocks);
    emit(o.here, o.carry);
  }
  // pages whose table isn't in the report any more (or isn't a table now): as ordinary pages, at the end
  for (const p of layout.pages) {
    if (!p.continues || used.has(p)) continue;
    const o = itemsOf(p.blocks);
    emit(o.here, o.carry);
  }
  return { geometry, pages };
}

/** Whether a block's data is a chart the exports can draw (an editable chart, a picture or a Tableau cross table). */
export const isDrawnChart = (d: SheetData): boolean => !!d.chart && (!!d.chart.model || !!d.chart.picture || !!d.chart.table);

const emptyData = (title: string): SheetData => ({ sheet: title, columns: [], rows: [], totalRows: 0, isComplete: true });

/** The contents: every placed visual's heading and its page (`first`: the number of the plan's first page). */
export function placedContents(plan: PlacedPlan, first: number, groups = false): Array<{ title: string; page: number; group?: boolean }> {
  return plan.pages.flatMap((p, i) =>
    p.items
      .filter((it) => it.kind !== 'text' && !it.continued && it.title)
      .flatMap((it) => [{ title: it.title, page: first + i }, ...(groups ? (it.groups ?? []).map((g) => ({ title: g.text, page: first + g.page, group: true })) : [])]),
  );
}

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
