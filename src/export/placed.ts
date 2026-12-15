// The report builder's layout, ready for the exporters: every placed visual's box on its page
// (points), what it shows, and the rows of a table that fit its box. Rows that don't fit continue
// on pages right after that page, in the same column as the visual (its width, the page's height) ("(continued)"). One plan, used by PDF and PowerPoint
// (step 3: Word and Excel), so all formats split a long table the same way.

import type { LayoutBlock, LayoutPage, ReportLayout, TextContent } from '../app/store';
import type { ChartModel } from '../charts/model';
import { isNumericCell, type CrossTable } from '../charts/crossTable';
import { blockBox, pageGeometry, readingOrder, type PageGeometry } from '../builder/model';
import type { SheetData } from '../tableau/sheets';
import type { PdfOptions } from './pdf';
import type { ReportContext } from '../report/context';
import { bandStarts, paginate, rowsLabel, tableGrid, type TableGrid } from './placedTable';
import { DEFAULT_METRICS, type TableMetrics } from '../report/tableStyle';

/** A block's heading line, in points (the builder draws the same). */
export const HEAD_PT = 15;
/** A table row, in points (7.5 pt text on one line): a table's own text size changes it (TableGrid.metrics.rowPt). */
export const ROW_PT = 14;
/** A table's column header: up to two lines (TableGrid.metrics.headerPt for a table's own size). */
export const HEADER_PT = 23;
/** The space kept around every placed visual (half on each side), so neighbours never touch. */
export const GAP_PT = 8;

/** A block's box inside its grid cells (the gap taken off). */
export const inset = (b: Box): Box => ({ x: b.x + GAP_PT / 2, y: b.y + GAP_PT / 2, width: b.width - GAP_PT, height: b.height - GAP_PT });

// Character widths in hundredths of an em for ' ' to '~', each the wider of Roboto and Times (the
// PDF's sans and serif table fonts; Office's Calibri and Times New Roman are no wider), so a text
// cut to these never runs past its column in either font. Bold: Roboto Medium and Times Bold.
// prettier-ignore
const EM_REGULAR = [25,34,41,62,57,84,78,34,35,35,50,57,25,34,27,42,57,57,57,57,57,57,57,57,57,57,28,28,57,57,57,48,93,73,67,67,73,62,56,73,73,34,56,73,62,89,73,73,64,73,67,60,62,73,73,95,73,73,62,34,42,34,47,50,34,55,57,53,57,54,35,57,56,28,28,51,28,88,56,58,57,57,34,52,33,56,50,76,50,50,50,48,25,48,69];
// prettier-ignore
const EM_BOLD = [25,34,56,61,57,100,84,34,35,35,50,57,25,34,28,40,57,57,57,57,57,57,57,57,57,57,34,34,57,57,57,50,93,73,67,73,73,67,62,78,78,39,56,78,67,95,73,78,64,78,73,61,67,73,73,100,73,73,67,34,42,34,59,50,34,54,57,53,57,54,36,57,56,28,34,56,28,88,56,57,57,57,45,52,34,56,50,75,51,50,51,40,25,40,67];
/** "…": Times' is a full em (Roboto's 0.67). */
const ELLIPSIS_EM = 1;
/** Courier's every character (monospace tables: TableMetrics.charEm 0.6). */
const MONO_EM = 0.6;

/** One character's width in em in the proportional fonts: accented letters as their base letter, wide (CJK) ones a full em. */
function propEm(ch: string, bold: boolean): number {
  let code = ch.codePointAt(0) ?? 32;
  if (code > 126) code = ch.normalize('NFD').codePointAt(0) ?? code;
  if (code >= 32 && code <= 126) return (bold ? EM_BOLD : EM_REGULAR)[code - 32] / 100;
  return code >= 0x2e80 ? 1 : 0.75;
}

/**
 * Each character's width in em. Monospace (charEm 0.6) is Courier's 0.6, unless the text has a
 * character Courier lacks: the PDF then prints the whole cell in Roboto (pdf.ts), so it's measured so.
 */
function emsOf(text: string, charEm: number, bold: boolean): number[] {
  const chars = [...text];
  if (charEm >= MONO_EM && chars.every((c) => (c.codePointAt(0) ?? 0) <= 0xff)) return chars.map(() => MONO_EM);
  return chars.map((c) => propEm(c, bold));
}
const sum = (xs: number[]) => xs.reduce((a, x) => a + x, 0);

/** The longest start of `text` that fits `room` em with `tail` em ("…") after it (one character at least). */
function cutTo(text: string, room: number, charEm: number, bold: boolean, tail = ELLIPSIS_EM): string {
  const chars = [...text];
  const ems = emsOf(text, charEm, bold);
  let n = 0;
  for (let w = 0; n < chars.length && w + ems[n] + tail <= room; ) w += ems[n++];
  return chars.slice(0, Math.max(1, n)).join('');
}

/**
 * A text cut to what fits a column of `width` points at `fontSize` (one line), with "…".
 * `charEm`: the font's average character width in em (TableMetrics.charEm: 0.6 for monospace).
 * Never longer than the average allows (so ordinary text is cut exactly as it always was), and
 * never wider than the characters' own widths: a run of capitals is wider than the average and
 * would otherwise run into the next column. `bold`: the line is drawn bold (bands, totals).
 */
export function fitText(text: string, width: number, fontSize: number, charEm = 0.52, bold = false): string {
  const max = Math.max(3, Math.floor(width / (fontSize * charEm)));
  const room = width / fontSize;
  if (text.length <= max && sum(emsOf(text, charEm, bold)) <= room) return text;
  const byCount = text.slice(0, max - 1);
  const byWidth = cutTo(text, room, charEm, bold);
  return `${(byWidth.length < byCount.length ? byWidth : byCount).trimEnd()}…`;
}

/**
 * A block's heading cut to `width` points at `fontSize` (bold, one line), by the characters' own widths only:
 * the average-width cap of fitText would shorten headings that fit. On a continuation, " (continued)" is kept
 * and the title is cut before it; only when not even a letter of the title would fit beside it is it left out.
 */
export function fitHeading(title: string, continued: boolean, width: number, fontSize: number): string {
  // the bold table runs about 5% wide of the real glyphs ("KPI Gross Revenue" measures 76.7 pt at 9 pt, the table 81):
  // that slack keeps headings that fit whole, and stays inside the gap between blocks
  const room = (width * 1.05) / fontSize;
  const ems = (t: string) => sum(emsOf(t, 0.52, true));
  const full = continued ? `${title} (continued)` : title;
  if (ems(full) <= room) return full;
  if (continued) {
    const tail = ' (continued)';
    const left = room - ems(tail);
    if (left >= ELLIPSIS_EM + ems(title.slice(0, 3))) return `${cutTo(title, left, 0.52, true).trimEnd()}…${tail}`;
  }
  return `${cutTo(title, room, 0.52, true).trimEnd()}…`;
}

/**
 * Where a line may break, as pdfmake's Unicode line breaking finds it for the characters column
 * headers have: after a space, after - / ? ! | } – unless a digit or a space follows ("Sub-" |
 * "Category", but "10-20" stays whole), and on both sides of —. Each piece keeps its spaces.
 */
function breakPieces(text: string): string[] {
  const out: string[] = [];
  const chars = [...text];
  let cur = '';
  chars.forEach((c, i) => {
    const next = chars[i + 1] ?? '';
    if (c === '—' && cur && !cur.endsWith(' ')) {
      out.push(cur);
      cur = '';
    }
    cur += c;
    if (c === ' ' ? next !== ' ' : /[-/?!|}–—]/.test(c) && next !== '' && !/[\s\d]/.test(next)) {
      out.push(cur);
      cur = '';
    }
  });
  if (cur) out.push(cur);
  return out;
}

/**
 * A column header (bold) cut to what fits two lines of its column: a header row is two lines
 * high, so a third line would push the table past its box. The text is wrapped the way pdfmake
 * wraps it (as much as fits on a line, breaking where breakPieces says, a piece longer than a
 * whole line broken inside it), with the widths above, which are never narrower than the fonts'
 * own: if this fits two lines, the PDF's wrap does too, and Word's and PowerPoint's (Calibri is
 * narrower). When it doesn't, the second line ends in "…".
 */
export function fitHeader(text: string, width: number, fontSize: number, charEm = 0.52): string {
  const flat = text.replace(/\s+/g, ' ').trim();
  if (!flat) return text;
  const room = width / fontSize;
  const widthOf = (s: string) => sum(emsOf(s, charEm, true));
  const pieces = breakPieces(flat);
  const lines: string[] = [];
  let line = '';
  let w = 0; // the line's width with its trailing space (which doesn't count at the line's end)
  while (pieces.length && lines.length < 3) {
    const piece = pieces[0];
    const pw = widthOf(piece);
    const inked = widthOf(piece.trimEnd());
    if (!line && inked > room) {
      // longer than a whole line: broken inside, after as many characters as fit
      const part = cutTo(piece, room, charEm, true, 0);
      lines.push(part);
      pieces[0] = piece.slice(part.length);
      if (!pieces[0].trim()) pieces.shift();
    } else if (!line || w + inked <= room) {
      line += piece;
      w += pw;
      pieces.shift();
    } else {
      lines.push(line);
      line = '';
      w = 0;
    }
  }
  if (line) lines.push(line);
  if (lines.length <= 2) return text.includes('\n') ? flat : text;
  // two lines: the first as it wraps, the rest cut to the second with "…" (without it in a
  // column too narrow for even one character and the "…")
  const first = lines[0];
  const rest = flat.slice(first.length).trimStart();
  const second = cutTo(rest, room, charEm, true).trimEnd();
  return widthOf(second) + ELLIPSIS_EM <= room ? `${first}${second}…` : `${first}${cutTo(rest, room, charEm, true, 0).trimEnd()}`;
}

/** A text table (Tableau text / highlight table) fitted to a block: what the PDF draws, row for row. */
export interface FittedCross {
  fontSize: number;
  widths: number[]; // points, summing to the block's width
  padX: number;
  padY: number;
  keyCols: number; // the row field columns before the values
  colField: string; // over the value columns ('' = none)
  heads: string[]; // row field labels, then the column keys (cut to two lines)
  rows: Array<Array<{ text: string; right: boolean; fill?: string; ink?: string }>>;
  more: number; // rows left out for room ("+N more rows")
  note: string; // the table's note, cut to one line ('' = none or no room)
}

/**
 * A text table fitted to a placed block of `width` × `height` points: the largest text size (9 down to 5 pt)
 * at which its columns fit across and its rows down; below that, the smallest size, columns shared out by
 * their texts' widths (texts cut with "…"), and as many rows as fit, the rest counted in `more`.
 * Without this, a table on a small block (a dashboard layout's) printed at full size over its neighbours.
 */
export function fitCrossTable(t: CrossTable, width: number, height: number): FittedCross {
  const nRow = Math.max(1, t.rowFields.length);
  const cols = nRow + t.colKeys.length;
  const padX = 3;
  const padY = 2;
  const heads = [...[...Array(nRow).keys()].map((i) => t.rowFields[i] ?? ''), ...t.colKeys];
  const cellsOf = (r: CrossTable['rows'][number]) => [
    ...[...Array(nRow).keys()].map((i) => ({ text: r.keys[i] ?? '', right: false } as { text: string; right: boolean; fill?: string; ink?: string })),
    ...t.colKeys.map((_, j) => {
      const c = r.cells[j];
      return { text: c?.text ?? '', right: isNumericCell(c), ...(c?.fill ? { fill: c.fill, ink: c.ink } : {}) };
    }),
  ];
  const all = t.rows.map(cellsOf);
  const em = (text: string, bold: boolean) => sum(emsOf(text, 0.52, bold));
  // a column's natural width in em: its longest cell, or its header over two lines (its longest word at least)
  const natural = [...Array(cols).keys()].map((j) => {
    const head = heads[j].trim();
    const words = head.split(/\s+/).map((w) => em(w, true));
    const headEm = Math.max(0, ...words, em(head, true) / 2);
    return Math.max(headEm, ...all.map((r) => em(r[j].text, false)));
  });
  const noteText = t.notes[0] ?? '';
  const lineOf = (f: number) => f * 1.17 + 2 * padY + 0.5;
  const need = (f: number, rows: number) => {
    // a header of several words may wrap once the columns are shared out: room for its second line
    const twoLines = heads.some((h, j) => /\s/.test(h.trim()) || em(h, true) > natural[j] + 0.01);
    return (t.colField ? lineOf(f) : 0) + (twoLines ? lineOf(f) + f * 1.17 : lineOf(f)) + rows * lineOf(f) + (noteText ? 9 : 0);
  };
  const across = (f: number) => natural.reduce((a, n) => a + n * f + 2 * padX, 0);
  let fontSize = 5;
  for (let f = 9; f >= 5; f -= 0.5) {
    if (across(f) <= width && need(f, all.length) <= height) {
      fontSize = f;
      break;
    }
    if (f === 5) {
      // nothing fits whole: the largest size whose columns fit across, rows cut below
      for (let g = 9; g >= 5; g -= 0.5) if (across(g) <= width || g === 5) { fontSize = g; break; }
    }
  }
  // columns share the block's width in proportion to their natural widths
  const nat = natural.map((n) => n * fontSize + 2 * padX);
  const k = width / Math.max(1, sum(nat));
  const widths = nat.map((n) => n * k);
  let shown = all.length;
  const showNote = noteText && need(fontSize, 0) + lineOf(fontSize) <= height;
  const room = height - need(fontSize, 0) + (showNote ? 0 : noteText ? 9 : 0);
  const fitRows = Math.max(1, Math.floor(room / lineOf(fontSize)));
  if (fitRows < all.length) shown = Math.max(1, fitRows - 1); // a line for "+N more rows"
  const cut = (text: string, w: number, bold: boolean) => (text ? fitText(text, Math.max(4, w - 2 * padX), fontSize, 0.52, bold) : text);
  return {
    fontSize,
    widths,
    padX,
    padY,
    keyCols: nRow,
    colField: t.colField ? fitText(t.colField, Math.max(4, sum(widths.slice(nRow)) - 2 * padX), fontSize, 0.52, true) : '',
    heads: heads.map((h, j) => (h ? fitHeader(h, Math.max(4, widths[j] - 2 * padX), fontSize) : h)),
    rows: all.slice(0, shown).map((r) => r.map((c, j) => ({ ...c, text: cut(c.text, widths[j], false) }))),
    more: all.length - shown,
    note: showNote ? fitText(noteText, width, 6.5) : '',
  };
}

export interface Box {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface PlacedItem {
  box: Box; // on the page, in points (inside the border, when there is one)
  /** "Borders around visuals": the border's box (light line, rounded corners); the content is FRAME_PAD inside it */
  frame?: Box;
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

/** How many table rows fit a box (one line each, under the heading and the column header), at a table's sizes. */
export const rowsThatFit = (height: number, m: TableMetrics = DEFAULT_METRICS): number => Math.max(1, Math.floor((height - HEAD_PT - m.headerPt - 2) / m.rowPt));

/** How many table lines fit a box: a Form has no column header. `m`: the table's sizes (TableGrid.metrics). */
export const linesThatFit = (height: number, header: boolean, m: TableMetrics = DEFAULT_METRICS): number =>
  header ? rowsThatFit(height, m) : Math.max(1, Math.floor((height - HEAD_PT - 2) / m.rowPt));

/** "Borders around visuals": points between a visual's border and its content. */
export const FRAME_PAD = 5;
/** The border: a light line with rounded corners (points). */
export const FRAME = { color: '#C3CCD6', width: 0.75, radius: 6 } as const;

/** Pages, boxes and table slices for a layout; `sources` is keyed by block id. */
export function planPlaced(layout: ReportLayout, page: PdfOptions, sources: Map<string, PlacedSource>, ctx: ReportContext): PlacedPlan {
  const geometry = pageGeometry(page.pageSize, page.orientation);
  const full: Box = inset({ ...geometry.usable });
  const pages: PlacedPage[] = [];
  type Carry = { block: string; item: PlacedItem; slices: Array<{ from: number; to: number }>; box: Box; frame?: Box };
  // "Borders around visuals": each visual's border on its box, the content a little inside it
  const framed = !!ctx.blockBorders;
  const padIn = (b: Box): Box => ({ x: b.x + FRAME_PAD, y: b.y + FRAME_PAD, width: Math.max(1, b.width - 2 * FRAME_PAD), height: Math.max(1, b.height - 2 * FRAME_PAD) });
  // pages a table continues on that have the person's own visuals beside it
  const conts = new Map<string, LayoutPage>();
  for (const p of layout.pages) if (p.continues) conts.set(`${p.continues.block}|${p.continues.part}`, p);
  const used = new Set<LayoutPage>();

  /** A page's visuals as items, and its tables that run on past their box. */
  const itemsOf = (list: LayoutBlock[]): { here: PlacedItem[]; carry: Carry[] } => {
    const here: PlacedItem[] = [];
    const carry: Carry[] = [];
    for (const block of [...list].sort((a, b) => a.row - b.row || a.col - b.col)) {
      const outer = inset(blockBox(block, geometry));
      const frame = framed && block.source.kind !== 'text' ? outer : undefined;
      const box = frame ? padIn(frame) : outer;
      if (block.source.kind === 'text') {
        // a text box: its words, as typed (an empty one is left out)
        if (block.text?.paragraphs.some((p) => p.runs.some((r) => r.text.trim()))) here.push({ box, title: '', continued: false, kind: 'text', data: emptyData('Text box'), text: block.text });
        continue;
      }
      const src = sources.get(block.id);
      const title = src?.title ?? '';
      if (!src?.data) {
        here.push({ box, frame, title, continued: false, kind: 'note', data: emptyData(title), note: src?.problem ?? "This visual couldn't be read." });
        continue;
      }
      const data = src.data;
      if (isDrawnChart(data)) {
        here.push({ box, frame, title, continued: false, kind: 'chart', data });
        continue;
      }
      // a table (also a chart that couldn't be built: its rows, as the other exports do), as lines:
      // group bands, rows, totals (or a Form's records), split where the box and the pages end
      const table = { ...data, chart: undefined };
      const grid = tableGrid(table, ctx);
      const header = !grid.form;
      const slices = paginate(grid, linesThatFit(box.height, header, grid.metrics), linesThatFit(frame ? full.height - 2 * FRAME_PAD : full.height, header, grid.metrics));
      const item: PlacedItem = { box, frame, title, continued: false, kind: 'table', data: table, grid, lineFrom: slices[0].from, lineTo: slices[0].to, rowsText: rowsLabel(grid, slices[0].from, slices[0].to), full: table };
      here.push(item);
      carry.push({ block: block.id, item, slices, box, frame });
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
      const frame: Box | undefined = c.frame ? { x: c.frame.x, width: c.frame.width, y: full.y, height: full.height } : undefined;
      const box: Box = frame ? padIn(frame) : { x: c.box.x, width: c.box.width, y: full.y, height: full.height };
      const pageOf = [at];
      c.slices.slice(1).forEach((sl, k) => {
        const cont: PlacedItem = { ...c.item, box, frame, continued: true, lineFrom: sl.from, lineTo: sl.to, rowsText: rowsLabel(c.item.grid!, sl.from, sl.to), groups: undefined };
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
/** The least plot height of a placed chart (points): below it a chart has no room for its bars. */
const PLACED_MIN_PLOT = 40;

export async function drawPlacedCharts(plan: PlacedPlan): Promise<void> {
  const charts = placedCharts(plan);
  if (!charts.length) return;
  const { chartSvg, PDF_CHART_FONT_SIZE } = await import('../charts/render');
  for (const { model, item } of charts) {
    const height = item.box.height - HEAD_PT - 4;
    // the chart drawn at its block's own height: a taller image would be shrunk whole into the block, its text
    // with it (short blocks, such as a dashboard layout's, printed charts with unreadable labels)
    const plot = Math.max(PLACED_MIN_PLOT, Math.round(height - (model.caption ? 44 : 34)));
    try {
      const { svg, width, height: h } = chartSvg({ ...model, height: plot }, { width: Math.round(item.box.width), fontSize: PDF_CHART_FONT_SIZE, maxHeight: Math.round(height), minPlot: PLACED_MIN_PLOT });
      item.data = { ...item.data, chart: { ...item.data.chart!, svg, width, height: h } };
    } catch (err) {
      item.data = { ...item.data, chart: { ...item.data.chart!, model: undefined, problem: `the chart couldn't be drawn: ${err instanceof Error ? err.message : String(err)}` } };
    }
  }
}
