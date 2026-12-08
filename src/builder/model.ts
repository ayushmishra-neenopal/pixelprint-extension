// The report builder's layout: pages of visuals placed on a snap grid (12 columns × 24 rows over
// the page's usable area, inside the margins). Pure functions: no DOM, no Tableau.

import { GRID_COLS, GRID_ROWS, type LayoutBlock, type LayoutPage, type Orientation, type PageSize, type ReportLayout, type ShowAs, type TextContent } from '../app/store';
import { MARGIN, PAGE_POINTS } from '../report/page';

export { GRID_COLS, GRID_ROWS };

export const newId = (): string => Math.random().toString(36).slice(2, 10);
export const emptyPage = (): LayoutPage => ({ id: newId(), blocks: [] });
export const emptyLayout = (): ReportLayout => ({ pages: [emptyPage()] });

/** A page in points: its size and the usable area inside the margins. "Automatic" is landscape (dashboards are wide). */
export interface PageGeometry {
  width: number;
  height: number;
  landscape: boolean;
  usable: { x: number; y: number; width: number; height: number };
}

export function pageGeometry(pageSize: PageSize, orientation: Orientation): PageGeometry {
  const [w, h] = PAGE_POINTS[pageSize] ?? PAGE_POINTS.A4;
  const landscape = orientation !== 'portrait';
  const width = landscape ? h : w;
  const height = landscape ? w : h;
  return {
    width,
    height,
    landscape,
    usable: { x: MARGIN.left, y: MARGIN.top, width: width - MARGIN.left - MARGIN.right, height: height - MARGIN.top - MARGIN.bottom },
  };
}

/** A block's box on its page, in points. */
export function blockBox(b: Pick<LayoutBlock, 'col' | 'span' | 'row' | 'rows'>, g: PageGeometry): { x: number; y: number; width: number; height: number } {
  const cw = g.usable.width / GRID_COLS;
  const rh = g.usable.height / GRID_ROWS;
  return { x: g.usable.x + b.col * cw, y: g.usable.y + b.row * rh, width: b.span * cw, height: b.rows * rh };
}

export type Cell = Pick<LayoutBlock, 'col' | 'span' | 'row' | 'rows'>;

export const overlaps = (a: Cell, b: Cell): boolean => a.col < b.col + b.span && b.col < a.col + a.span && a.row < b.row + b.rows && b.row < a.row + a.rows;

export const inside = (c: Cell): boolean => c.col >= 0 && c.row >= 0 && c.span >= 1 && c.rows >= 1 && c.col + c.span <= GRID_COLS && c.row + c.rows <= GRID_ROWS;

/** Whether a box fits on the page: inside the grid and over no other block (`ignore`: the block being moved). */
export function fits(page: LayoutPage, c: Cell, ignore?: string): boolean {
  const held = heldBy(page);
  return inside(c) && !page.blocks.some((b) => b.id !== ignore && overlaps(b, c)) && !(held && overlaps(held, c));
}

/** On a page a table continues on: the table's column, top to bottom (kept free for its rows). */
export function heldBy(page: LayoutPage): Cell | undefined {
  const c = page.continues;
  return c ? { col: c.col, span: c.span, row: 0, rows: GRID_ROWS } : undefined;
}

/** The free spot nearest to (col, row) for a span × rows box, or undefined when the page is full. */
export function nearestFree(page: LayoutPage, span: number, rows: number, col = 0, row = 0, ignore?: string): Cell | undefined {
  let best: Cell | undefined;
  let bestDist = Infinity;
  for (let r = 0; r + rows <= GRID_ROWS; r++) {
    for (let c = 0; c + span <= GRID_COLS; c++) {
      const cell = { col: c, span, row: r, rows };
      if (!fits(page, cell, ignore)) continue;
      const d = (r - row) ** 2 * 1.5 + (c - col) ** 2; // prefer staying on the same rows
      if (d < bestDist) {
        bestDist = d;
        best = cell;
      }
    }
  }
  return best;
}

/** A new block's size: the dashboard full width; a table full width; a chart half width. */
export function defaultSize(kind: 'dashboard' | 'sheet' | 'text', show: ShowAs): { span: number; rows: number } {
  if (kind === 'text') return { span: 6, rows: 3 };
  if (kind === 'dashboard') return { span: 12, rows: 14 };
  return show === 'table' ? { span: 12, rows: 9 } : { span: 6, rows: 10 };
}

/** Blocks in reading order: page by page, top to bottom, left to right. */
export function readingOrder(layout: ReportLayout): Array<{ block: LayoutBlock; page: number }> {
  return layout.pages.flatMap((p, page) =>
    [...p.blocks].sort((a, b) => a.row - b.row || a.col - b.col).map((block) => ({ block, page })),
  );
}

/** The worksheets a layout uses (each once, reading order) and whether it has the dashboard picture. */
export function contentsOf(layout: ReportLayout): { sheets: string[]; dashboardPicture: boolean } {
  const sheets: string[] = [];
  let dashboardPicture = false;
  for (const { block } of readingOrder(layout)) {
    if (block.source.kind === 'dashboard') dashboardPicture = true;
    else if (block.source.kind === 'sheet' && !sheets.includes(block.source.sheet)) sheets.push(block.source.sheet);
  }
  return { sheets, dashboardPicture };
}

/** Where a visual already is ("page 2"), for the palette. */
export function pagesOf(layout: ReportLayout, key: string): number[] {
  const out: number[] = [];
  layout.pages.forEach((p, i) => {
    if (p.blocks.some((b) => keyOf(b) === key)) out.push(i + 1);
  });
  return out;
}

/** A visual's key: 'dashboard' or the worksheet's name. */
export const keyOf = (b: Pick<LayoutBlock, 'source' | 'id'>): string => (b.source.kind === 'dashboard' ? 'dashboard' : b.source.kind === 'text' ? `text:${b.id}` : b.source.sheet);

/** A layout for a report saved before the builder: its visuals two per row, the dashboard first. */
export function autoLayout(sheets: string[], dashboardPicture: boolean, showOf: (sheet: string) => ShowAs): ReportLayout {
  const layout: ReportLayout = { pages: [] };
  let page = emptyPage();
  const place = (block: Omit<LayoutBlock, 'col' | 'row' | 'id'>) => {
    let spot = nearestFree(page, block.span, block.rows);
    if (!spot) {
      layout.pages.push(page);
      page = emptyPage();
      spot = nearestFree(page, block.span, block.rows)!;
    }
    page.blocks.push({ ...block, id: newId(), col: spot.col, row: spot.row });
  };
  if (dashboardPicture) place({ source: { kind: 'dashboard' }, show: 'tableau', ...defaultSize('dashboard', 'tableau') });
  for (const sheet of sheets) {
    const show = showOf(sheet);
    place({ source: { kind: 'sheet', sheet }, show, span: 6, rows: 11 });
  }
  layout.pages.push(page);
  return layout;
}

/** A layout read from a saved report, made safe: known shapes only, blocks inside the grid. */
export function cleanLayout(raw: unknown): ReportLayout | undefined {
  const pages = (raw as ReportLayout | undefined)?.pages;
  if (!Array.isArray(pages)) return undefined;
  const isObject = (v: unknown) => !!v && typeof v === 'object' && !Array.isArray(v);
  const out: ReportLayout = {
    pages: pages.map((p) => ({
      id: typeof p?.id === 'string' ? p.id : newId(),
      ...(p?.continues && typeof p.continues.block === 'string'
        ? { continues: { block: p.continues.block, part: Math.max(1, clamp(p.continues.part, 1, 9999)), col: clamp(p.continues.col, 0, GRID_COLS - 1), span: clamp(p.continues.span, 1, GRID_COLS) } }
        : {}),
      blocks: (Array.isArray(p?.blocks) ? p.blocks : [])
        .filter((b) => b && (b.source?.kind === 'dashboard' || b.source?.kind === 'text' || (b.source?.kind === 'sheet' && typeof b.source.sheet === 'string')))
        .map((b) => ({
          id: typeof b.id === 'string' ? b.id : newId(),
          source: b.source.kind === 'dashboard' ? { kind: 'dashboard' as const } : b.source.kind === 'text' ? { kind: 'text' as const } : { kind: 'sheet' as const, sheet: (b.source as { sheet: string }).sheet },
          ...(b.source.kind === 'text' ? { text: cleanText(b.text) } : {}),
          show: (['table', 'chart', 'tableau'] as const).includes(b.show) ? b.show : 'table',
          col: clamp(b.col, 0, GRID_COLS - 1),
          span: clamp(b.span, 1, GRID_COLS),
          row: clamp(b.row, 0, GRID_ROWS - 1),
          rows: clamp(b.rows, 1, GRID_ROWS),
          ...(typeof b.title === 'string' && b.title ? { title: b.title } : {}),
          // the visual's own settings and filters (made in the builder's right panel)
          ...(isObject(b.setting) ? { setting: b.setting } : {}),
          ...(Array.isArray(b.filters) ? { filters: b.filters } : {}),
        }))
        .filter(inside),
    })),
  };
  if (!out.pages.length) out.pages.push(emptyPage());
  return out;
}

const clamp = (v: unknown, lo: number, hi: number) => Math.min(hi, Math.max(lo, Math.round(Number(v) || 0)));

/** A text box's words from a saved report, made safe. */
export function cleanText(raw: unknown): TextContent {
  const t = raw as Partial<TextContent> | undefined;
  const color = (c: unknown) => (typeof c === 'string' && /^#[0-9a-f]{6}$/i.test(c) ? c : undefined);
  return {
    size: clamp(t?.size ?? 11, 6, 72),
    paragraphs: (Array.isArray(t?.paragraphs) ? t!.paragraphs : [{ runs: [] }]).map((p) => ({
      runs: (Array.isArray(p?.runs) ? p.runs : [])
        .filter((r) => typeof r?.text === 'string')
        .map((r) => ({ text: r.text, ...(r.bold ? { bold: true } : {}), ...(r.italic ? { italic: true } : {}), ...(r.underline ? { underline: true } : {}), ...(color(r.color) ? { color: color(r.color) } : {}) })),
      ...(p?.align === 'center' || p?.align === 'right' ? { align: p.align } : {}),
      ...(p?.bullet ? { bullet: true } : {}),
    })),
  };
}

/** A new text box's words: empty, 11 pt. */
export const emptyText = (): TextContent => ({ paragraphs: [{ runs: [] }], size: 11 });

/** Whether a text box has any words. */
export const hasText = (t: TextContent | undefined): boolean => !!t?.paragraphs.some((p) => p.runs.some((r) => r.text.trim()));
