import type { TDocumentDefinitions, TFontContainer } from 'pdfmake/build/pdfmake';
import { cleanColumnName } from '../report/columns';
import { filtersForSheet, fingerprint, formatGenerated, REPORT_LOCALE, NO_FILTERS_TEXT, type ReportContext } from '../report/context';
import { LOGO_PNG_BASE64 } from '../report/logo';
import { brandTextColor, contrastText, restyleNumber } from '../report/template';
import { cellStyle, rowStyle, type CellStyle } from '../report/conditional';
import { groupSheet, totalLabelColumn, totalWording } from '../report/groups';
import { buildFormModel, formLines, styleNumbers, type FormModel } from '../report/model';
import { MARGIN, pageLayout } from '../report/page';
import { themeOf, type ReportTheme } from '../report/theme';
import type { SheetChart } from '../charts/model';
import { isNumericCell, type CrossTable } from '../charts/crossTable';
import type { Cell, SheetData } from '../tableau/sheets';
import { FRAME, fitCrossTable, fitHeader, fitHeading, fitText, placedContents, type FittedCross, type PlacedItem, type PlacedPlan } from './placed';
import { gridWidths, type GridLine, type TableGrid } from './placedTable';
import { DEFAULT_TABLE_SIZE, TABLE_FONTS, tableFont, tableLook, type TableFont } from '../report/tableStyle';

export interface PdfOptions {
  pageSize: 'A4' | 'LETTER' | 'LEGAL';
  orientation: 'auto' | 'portrait' | 'landscape';
}

export interface PdfResult {
  blob: Blob;
  pageCount: number;
}

const MUTED = '#7B8794';
const LINE = '#D9E2EC';
const ZEBRA = '#F5F7FA';

/**
 * Paginated report: every sheet starts on a new page with its title, the filters and
 * parameters, then a table whose header row repeats on each page. Header/footer with
 * "Page X of Y" on every page. Values are printed exactly as Tableau formats them.
 */
export async function buildPdf(ctx: ReportContext, sheets: SheetData[], options: PdfOptions, placed?: PlacedPlan): Promise<PdfResult> {
  // Loaded on demand: pdfmake + its Roboto fonts are ~2 MB and only needed on export; Times and
  // Courier only when a placed table uses them (Table style)
  const [{ default: pdfMake }, { default: vfs }, standard] = await Promise.all([
    import('pdfmake/build/pdfmake'),
    import('pdfmake/build/vfs_fonts'),
    standardFontContainers(standardFontsUsed(placed)),
  ]);
  pdfMake.addVirtualFileSystem(vfs);
  for (const container of standard) pdfMake.addFontContainer(container);

  // 5c: charts were drawn for this same layout (pageLayout) before the sheets got here
  const flow = pageLayout(options, sheets);
  // the report builder's pages: their own size and orientation ("Automatic" is landscape there)
  const landscape = placed ? placed.geometry.landscape : flow.landscape;
  const usableWidth = placed ? placed.geometry.usable.width : flow.usableWidth;
  const usableHeight = flow.height - MARGIN.top - MARGIN.bottom;

  let pageCount = 0;
  const generated = formatGenerated(ctx);
  const brand = ctx.brandColor; // fills, rules, watermark
  const ink = brandTextColor(brand); // brand-coloured text: readable even for a light brand colour
  const theme = themeOf(ctx.theme);
  const cover = !!ctx.coverPage;
  // first page of the report body (after cover/contents); the contents may span pages, but
  // "continued" on a second contents page is harmless
  const firstReportPage = 1 + (cover ? 1 : 0) + (ctx.contents ? 1 : 0);

  const doc: TDocumentDefinitions = {
    pageSize: options.pageSize,
    pageOrientation: landscape ? 'landscape' : 'portrait',
    pageMargins: [MARGIN.left, MARGIN.top, MARGIN.right, MARGIN.bottom],
    info: {
      title: ctx.title,
      author: 'PixelPrint',
      creator: 'PixelPrint',
      subject: ctx.filters.filter((f) => !f.isAll).map((f) => `${f.field}: ${f.description}`).join(' | ') || 'No filters',
      keywords: fingerprint(ctx, placed ? placed.pages.flatMap((p) => p.items.map((it) => ({ sheet: it.data.sheet, rows: it.data.rows.length }))) : sheets.map((s) => ({ sheet: s.sheet, rows: s.rows.length }))),
    },
    images: { logo: ctx.logo || `data:image/png;base64,${LOGO_PNG_BASE64}` },
    defaultStyle: { font: 'Roboto', fontSize: 9, color: '#1F2933' },
    styles: {
      title: { fontSize: 16, bold: true, color: ink },
      sheet: { fontSize: 12, bold: true, margin: [0, 2, 0, 2] },
      meta: { fontSize: 8, color: MUTED },
      blockHeading: { fontSize: 9, bold: true, color: ink, margin: [0, 10, 0, 3] },
      // 6e: filled brand header (classic/modern) or brand text over a rule (minimal)
      th: theme.headerFill ? { bold: true, color: contrastText(brand), fillColor: brand } : { bold: true, color: ink },
    },
    // 5d: faint diagonal text on every page (cover included), in the brand colour
    // the report builder lays its own watermark picture on top of each page (placedContent)
    ...(ctx.watermark && !(placed && ctx.watermarkImage) ? { watermark: { text: ctx.watermark, color: brand, opacity: 0.07, bold: true } } : {}),
    // 5d: a group's contents/bookmark marker must stay on the page where its table starts
    pageBreakBefore: (node: { pixelprintAnchor?: string }, following: Array<{ id?: string }>) =>
      !!node.pixelprintAnchor && !following.some((f) => f.id === node.pixelprintAnchor),
    header: (currentPage: number) =>
      cover && currentPage === 1
        ? null // the cover has no running header
        : {
            margin: [MARGIN.left, 22, MARGIN.right, 0],
            columns: [
              // Referenced by name from doc.images: embedded once, not once per page.
              ctx.logo ? { image: 'logo', fit: [120, 22], width: 'auto' } : { image: 'logo', width: 18 },
              { text: ctx.title, fontSize: 9, bold: true, color: ink, margin: [6, 4, 0, 0] },
              { text: !placed && currentPage > firstReportPage ? 'continued' : '', fontSize: 8, color: MUTED, alignment: 'right', margin: [0, 5, 0, 0] },
            ],
          },
    footer: (currentPage: number, totalPages: number) => {
      pageCount = totalPages;
      if (cover && currentPage === 1) return null; // no page number on the cover
      return {
        margin: [MARGIN.left, 14, MARGIN.right, 0],
        columns: [
          // the footer text takes all the width the page number leaves (it used to get half and wrapped)
          { text: footerLine(ctx, generated), fontSize: 7, color: MUTED, width: '*' },
          { text: `Page ${currentPage} of ${totalPages}`, fontSize: 8, alignment: 'right', color: MUTED, width: 'auto', margin: [12, 0, 0, 0] },
        ],
      };
    },
    content: placed
      ? [
          ...(cover ? withWatermark(coverPage(ctx, generated, usableWidth), ctx, placed, true) : []),
          ...(ctx.contents ? withWatermark(placedContentsPage(placed, ink, 1 + (cover ? 1 : 0) + 1, ctx.contentsGroups ?? true), ctx, placed, true) : []),
          ...placedContent(ctx, placed, ink),
        ]
      : [
          ...(cover ? coverPage(ctx, generated, usableWidth) : []),
          ...(ctx.contents ? [contentsPage(ink)] : []),
          ...sheets.flatMap((data, i) => sheetSection(ctx, data, generated, usableWidth, i > 0, i, usableHeight)),
        ],
  };

  const blob = await pdfMake.createPdf(doc).getBlob();
  return { blob, pageCount };
}

/**
 * The report builder's pages: each visual at its place on the page (absolute positions), with its
 * heading. Tables show the rows that fit their box; the rest are on the continuation pages the
 * plan added after. Charts were drawn at their box's size (drawPlacedCharts).
 */
function placedContent(ctx: ReportContext, plan: PlacedPlan, ink: string): unknown[] {
  const out: unknown[] = [];
  plan.pages.forEach((page, i) => {
    if (i > 0) out.push({ text: '', pageBreak: 'before' });
    for (const item of page.items) {
      const f = item.frame;
      if (f) out.push({ absolutePosition: { x: f.x, y: f.y }, canvas: [{ type: 'rect', x: 0, y: 0, w: f.width, h: f.height, r: FRAME.radius, lineColor: FRAME.color, lineWidth: FRAME.width }] });
      out.push({ absolutePosition: { x: item.box.x, y: item.box.y }, columns: [{ width: item.box.width, stack: placedBlock(ctx, item, ink) }] });
    }
    // last on the page, so on top of the tables and charts
    out.push(...watermarkNode(ctx, plan));
  });
  return out;
}

/** The watermark picture over the whole page (nothing when there is none). */
function watermarkNode(ctx: ReportContext, plan: PlacedPlan): unknown[] {
  return ctx.watermarkImage ? [{ image: ctx.watermarkImage, absolutePosition: { x: 0, y: 0 }, width: plan.geometry.width, height: plan.geometry.height }] : [];
}

/** A cover or contents page's nodes with the watermark on top (before its page break), unless it skips those. */
function withWatermark(nodes: unknown[], ctx: ReportContext, plan: PlacedPlan, front: boolean): unknown[] {
  if (!ctx.watermarkImage || (front && ctx.watermarkSkipFront)) return nodes;
  const last = nodes[nodes.length - 1] as Record<string, unknown>;
  // the page break goes after the watermark, so it lands on this page
  if (last && last.pageBreak === 'after') return [...nodes.slice(0, -1), { ...last, pageBreak: undefined }, ...watermarkNode(ctx, plan), { text: '', pageBreak: 'after' }];
  return [...nodes, ...watermarkNode(ctx, plan)];
}

/** The report builder's contents page: every visual's heading and its page. */
function placedContentsPage(plan: PlacedPlan, ink: string, first: number, groups: boolean): unknown[] {
  const entries = placedContents(plan, first, groups);
  return [
    { text: 'Contents', fontSize: 16, bold: true, color: ink, margin: [0, 0, 0, 12] },
    {
      table: { widths: ['*', 'auto'], body: entries.length ? entries.map((e) => [{ text: e.title, ...(e.group ? { margin: [14, 0, 0, 0], fontSize: 8.5, color: MUTED } : {}) }, { text: String(e.page), alignment: 'right', color: MUTED }]) : [[{ text: 'No visuals yet', color: MUTED }, '']] },
      layout: { hLineWidth: () => 0, vLineWidth: () => 0, paddingTop: () => 3, paddingBottom: () => 3 },
    },
    { text: '', pageBreak: 'after' },
  ];
}

function placedBlock(ctx: ReportContext, item: PlacedItem, ink: string): unknown[] {
  if (item.kind === 'text') return textPdf(item.text!);
  const w = item.box.width;
  const h = item.box.height - 15; // under the heading (HEAD_PT)
  const rows = item.kind === 'table' ? (item.rowsText ?? '') : '';
  // pdfmake doesn't clip a no-wrap line: cut the heading to its block (less the row count) so narrow blocks side by
  // side, such as a row of KPI tiles from a dashboard layout, don't print their headings into each other.
  const rowsRoom = rows ? rows.length * 7 * 0.55 + 6 : 0;
  const head = {
    columns: [
      { text: fitHeading(item.title, !!item.continued, Math.max(1, w - rowsRoom), 9), fontSize: 9, bold: true, color: ink, noWrap: true, width: '*' },
      ...(rows ? [{ text: rows, fontSize: 7, color: MUTED, alignment: 'right', width: 'auto', margin: [6, 1.5, 0, 0] }] : []),
    ],
    margin: [0, 0, 0, 3.5],
  };
  if (item.kind === 'note') return [head, { text: item.note ?? '', style: 'meta', italics: true }];
  if (item.kind === 'table') return [head, placedGridPdf(ctx, item.grid!, item.lineFrom ?? 0, item.lineTo ?? item.grid!.lines.length, w)];
  const chart = item.data.chart!;
  if (chart.model && chart.svg) return [head, { svg: chart.svg, fit: [w, h], options: { warningCallback: svgWarning } }];
  if (!chart.model && chart.picture) {
    const p = chart.picture;
    return [
      head,
      p.captured && p.png ? { image: `data:image/png;base64,${p.png.base64}`, fit: [w, h] } : { svg: p.svg, fit: [w, h], options: { warningCallback: svgWarning } },
    ];
  }
  if (!chart.model && chart.table) return [head, placedCrossPdf(fitCrossTable(chart.table, w, h))];
  return [head, { text: `Chart not drawn: ${chart.problem ?? 'it could not be built'}`, style: 'meta', italics: true }];
}

/** A text box: its paragraphs (bullets in lists), runs bold / italic / underlined / coloured. */
function textPdf(t: NonNullable<PlacedItem['text']>): unknown[] {
  const runs = (p: (typeof t.paragraphs)[number]) =>
    p.runs.length
      ? p.runs.map((r) => ({ text: r.text, ...(r.bold ? { bold: true } : {}), ...(r.italic ? { italics: true } : {}), ...(r.underline ? { decoration: 'underline' } : {}), ...(r.color ? { color: r.color } : {}) }))
      : [{ text: ' ' }];
  const out: unknown[] = [];
  let list: unknown[] | undefined;
  for (const p of t.paragraphs) {
    const para = { text: runs(p), alignment: p.align ?? 'left' };
    if (p.bullet) {
      if (!list) out.push({ ul: (list = []), fontSize: t.size, lineHeight: 1.15, margin: [0, 0, 0, 1] });
      list.push(para);
    } else {
      list = undefined;
      out.push({ ...para, fontSize: t.size, lineHeight: 1.15, margin: [0, 0, 0, 1] });
    }
  }
  return out;
}

/**
 * A placed table's lines on this page: the column header (not for a Form), group bands, rows,
 * group and grand totals, or a Form's record headings and label/value pairs. Table style,
 * number style, rules and colour scales as the report sets them; font, text size and colours as
 * the table's own style sets them (tableLook). One line per row, cut to fit, so every row is no
 * taller than the plan's row (TableGrid.metrics): the table fills its box exactly as planned.
 */
function placedGridPdf(ctx: ReportContext, grid: TableGrid, from: number, to: number, width: number): unknown {
  const theme = themeOf(ctx.theme);
  const brand = ctx.brandColor;
  const look = tableLook(grid.style, theme, brand);
  const m = grid.metrics;
  const font = TABLE_FONTS[look.font].pdf;
  // pdfmake's default side padding (4 pt each side at 7.5 pt), grown with the text; set here
  // and taken off the columns exactly, so the table is never wider than its box
  const padX = 4 * (m.fontSize / DEFAULT_TABLE_SIZE);
  const cols = grid.weights.length;
  const widths = gridWidths(grid, width - cols * 2 * padX, m.minColPt);
  // a line across the table (band, record heading) has the whole width but its own padding
  const across = width - 2 * padX;
  // a Form record's heading is a size bigger than its rows: less padding keeps it a row high
  const titlePad = Math.max(0.5, m.padY - ((m.titleSize - m.fontSize) * 1.1719) / 2);
  // Times and Courier (PDF standard fonts) only have the Windows-1252 characters: a cell with
  // any other character is printed in Roboto, which has them (`roboto`: rows with such a cell)
  let fellBack = false;
  const fontOf = (text: string) => (font !== 'Roboto' && !winAnsi(text) ? ((fellBack = true), { font: 'Roboto' }) : {});
  const roboto: boolean[] = [];
  // Times' and Courier's lines are shorter than Roboto's (the plan's rows are Roboto's): the
  // difference goes into the padding, so a row is as tall in every font, as in the builder
  const extra = (size: number) => ((PDF_LINE_EM.Roboto - (PDF_LINE_EM[font] ?? PDF_LINE_EM.Roboto)) * size) / 2;
  const padOf = (i: number) => (kinds[i] === 'title' ? titlePad + (roboto[i] ? 0 : extra(m.titleSize)) : m.padY + (roboto[i] ? 0 : extra(m.fontSize)));
  const span = (cell: Record<string, unknown>) => [{ ...cell, colSpan: cols }, ...Array.from({ length: cols - 1 }, () => ({}))];
  const lines = grid.lines.slice(from, to);
  const body: unknown[][] = [];
  const kinds: Array<GridLine['kind'] | 'head' | 'total' | 'grand'> = [];
  const push = (row: unknown[], kind: (typeof kinds)[number]) => {
    body.push(row);
    kinds.push(kind);
    roboto.push(fellBack);
    fellBack = false;
  };
  if (grid.headers) {
    push(
      grid.headers.map((h, i) => {
        // two lines at most: a header row is no taller than the plan's
        const text = fitHeader(h, widths[i], m.fontSize, m.charEm);
        return {
          text,
          bold: true,
          alignment: grid.numeric[i] ? 'right' : 'left',
          color: look.headText,
          ...(look.headFill ? { fillColor: look.headFill } : {}),
          ...fontOf(text),
        };
      }),
      'head',
    );
  }
  for (const l of lines) {
    if (l.kind === 'band') {
      const text = fitText(l.text, across, m.fontSize, m.charEm, true);
      push(span({ text, noWrap: true, bold: true, color: brandTextColor(brand), ...(theme.bandFill ? { fillColor: tint(brand, 0.88) } : {}), ...fontOf(text) }), 'band');
    } else if (l.kind === 'title') {
      const text = fitText(l.text, across, m.titleSize, m.charEm, true);
      push(span({ text, noWrap: true, bold: true, fontSize: m.titleSize, color: l.style?.color ?? brandTextColor(brand), fillColor: l.style?.fill ?? tint(brand, 0.93), ...fontOf(text) }), 'title');
    } else {
      const total = l.role === 'total' || l.role === 'grand';
      push(
        l.cells.map((c, i) => {
          const text = fitText(c.text, widths[i], m.fontSize, m.charEm, !!c.style?.bold || total);
          // a conditional colour wins, then a Form label's grey; otherwise the table's text colour (the node's)
          const color = c.style?.color ?? (c.label ? MUTED : undefined);
          return {
            text,
            noWrap: true,
            alignment: c.align,
            ...(color ? { color } : {}),
            ...(c.style?.fill ? { fillColor: c.style.fill } : l.stripe && look.stripes ? { fillColor: ZEBRA } : {}),
            ...(c.style?.bold || total ? { bold: true } : {}),
            ...(c.doubleUnderline ? { decoration: 'underline', decorationStyle: 'double' } : {}),
            ...fontOf(text),
          };
        }),
        l.role === 'total' ? 'total' : l.role === 'grand' ? 'grand' : 'cells',
      );
    }
  }
  if (!body.length) push(span({ text: '' }), 'cells');
  return {
    table: { headerRows: grid.headers ? 1 : 0, widths, body },
    font,
    fontSize: m.fontSize,
    ...(look.text ? { color: look.text } : {}),
    layout: {
      // a line under the header; above totals; under each row as the table style says
      hLineWidth: (i: number) => {
        const below = kinds[i];
        if (i === 0) return 0;
        if (kinds[i - 1] === 'head') return 0.8;
        if (below === 'total' || below === 'grand') return 0.6;
        if (below === 'band') return theme.bandFill ? 0 : 0.6;
        return theme.rowLines === 'none' || grid.form ? 0 : 0.4;
      },
      vLineWidth: () => 0,
      // a header without a fill gets the brand-coloured rule under it
      hLineColor: (i: number) => (kinds[i - 1] === 'head' && !look.headFill ? brand : kinds[i] === 'band' ? brand : theme.rowLines === 'light' ? '#ECEFF3' : LINE),
      paddingLeft: () => padX,
      paddingRight: () => padX,
      paddingTop: padOf,
      paddingBottom: padOf,
    },
  };
}

/** A line's height in em in pdfmake (ascender − descender): Times' and Courier's from their AFM metrics. */
const PDF_LINE_EM: Record<string, number> = { Roboto: 1.1719, Times: 0.9, Courier: 0.786 };

// The characters Windows-1252 has beyond Latin-1 (what the PDF standard fonts can print).
const NOT_WIN_ANSI = /[^\u0000-\u00FF\u2013\u2014\u2018\u2019\u201A\u201C\u201D\u201E\u2020\u2021\u2022\u2026\u2030\u2039\u203A\u20AC\u2122\u0152\u0153\u0160\u0161\u017D\u017E\u0178\u0192\u02C6\u02DC]/;

/** Whether the PDF standard fonts (Times, Courier) can print every character of a text. */
function winAnsi(text: string): boolean {
  return !NOT_WIN_ANSI.test(text);
}

/** The table fonts a plan uses besides Roboto: pdfmake loads those only when needed. */
function standardFontsUsed(plan: PlacedPlan | undefined): Set<TableFont> {
  const out = new Set<TableFont>();
  for (const p of plan?.pages ?? []) for (const it of p.items) if (it.kind === 'table' && it.grid) out.add(tableFont(it.grid.style));
  out.delete('sans');
  return out;
}

/**
 * pdfmake's Times / Courier (the PDF standard fonts: metrics only, nothing to embed). They
 * register themselves only on a global pdfMake, which the module worker hasn't got, so buildPdf
 * adds them itself (addFontContainer).
 */
async function standardFontContainers(fonts: Set<TableFont>): Promise<TFontContainer[]> {
  return Promise.all([
    ...(fonts.has('serif') ? [import('pdfmake/build/standard-fonts/Times').then((x) => x.default)] : []),
    ...(fonts.has('mono') ? [import('pdfmake/build/standard-fonts/Courier').then((x) => x.default)] : []),
  ]);
}

/** 5d: logo, title, subtitle, note and date on a page of its own. */
function coverPage(ctx: ReportContext, generated: string, usableWidth: number): unknown[] {
  const note = (ctx.coverNote ?? '').trim();
  return [
    { canvas: [{ type: 'rect', x: 0, y: 0, w: usableWidth, h: 6, color: ctx.brandColor }], margin: [0, 30, 0, 50] },
    ctx.logo ? { image: 'logo', fit: [260, 100], margin: [0, 0, 0, 40] } : { image: 'logo', width: 48, margin: [0, 0, 0, 40] },
    { text: ctx.title, fontSize: 30, bold: true, color: brandTextColor(ctx.brandColor), margin: [0, 0, 0, 8] },
    ...(ctx.subtitle ? [{ text: ctx.subtitle, fontSize: 15, color: MUTED, margin: [0, 0, 0, 8] }] : []),
    ...(note ? [{ text: note, fontSize: 11, lineHeight: 1.35, margin: [0, 24, 0, 0] }] : []),
    { canvas: [{ type: 'line', x1: 0, y1: 0, x2: 160, y2: 0, lineWidth: 1, lineColor: LINE }], margin: [0, 36, 0, 10] },
    { text: `Generated ${generated}`, style: 'meta', fontSize: 9 },
    { text: 'PixelPrint', style: 'meta', fontSize: 9, pageBreak: 'after' },
  ];
}

/** 5d: clickable table of contents; also turns every entry into a PDF bookmark. */
function contentsPage(brand: string): unknown {
  return {
    toc: {
      title: { text: 'Contents', fontSize: 16, bold: true, color: brand, margin: [0, 0, 0, 12] },
      outlines: true,
      textMargin: [0, 3, 0, 3],
      numberStyle: { color: MUTED },
    },
    pageBreak: 'after',
  };
}

function sheetSection(ctx: ReportContext, data: SheetData, generated: string, usableWidth: number, newPage: boolean, index: number, usableHeight = 700): unknown[] {
  const title = data.displayName ?? data.sheet;
  if (data.columns.length === 0 && data.chart?.picture && !data.chart.model) {
    // the dashboard picture: its heading and the picture, fitted to one page (no rows, no filter list)
    return [
      { text: ctx.title, style: 'title', ...(newPage ? { pageBreak: 'before' } : {}) },
      ...(ctx.subtitle ? [{ text: ctx.subtitle, style: 'meta', fontSize: 10, margin: [0, 0, 0, 2] }] : []),
      { text: title, style: 'sheet', id: `sheet-${index}`, outline: true, outlineExpanded: true, ...(ctx.contents ? { tocItem: true, tocStyle: { bold: true } } : {}) },
      { text: `Generated ${generated}`, style: 'meta', margin: [0, 0, 0, 6] },
      ...withChart(data.chart, usableWidth, () => [], usableHeight - (ctx.subtitle ? 130 : 116)),
    ];
  }
  return [
    { text: ctx.title, style: 'title', ...(newPage ? { pageBreak: 'before' } : {}) },
    ...(ctx.subtitle ? [{ text: ctx.subtitle, style: 'meta', fontSize: 10, margin: [0, 0, 0, 2] }] : []),
    // 5d: the sheet is a contents entry and a PDF bookmark (bookmarks even without a contents page)
    { text: title, style: 'sheet', id: `sheet-${index}`, outline: true, outlineExpanded: true, ...(ctx.contents ? { tocItem: true, tocStyle: { bold: true } } : {}) },
    { text: `Generated ${generated} · ${data.rows.length.toLocaleString(REPORT_LOCALE)} rows`, style: 'meta' },
    keyValueBlock(
      'Filters applied',
      filtersForSheet(ctx, data.sheet).map((f) => [f.field.replace(/^\.+/, ''), f.description, f.isAll]),
      NO_FILTERS_TEXT,
    ),
    ...(ctx.parameters.length > 0 ? [keyValueBlock('Parameters', ctx.parameters.map((p) => [p.name, p.value, false]), '')] : []),
    { text: ' ', margin: [0, 4, 0, 0] },
    ...withChart(data.chart, usableWidth, () => (data.layout?.form ? formBlocks(buildFormModel(data, ctx), usableWidth, ctx, index) : dataTables(styleNumbers(data, ctx), usableWidth, ctx, index))),
  ];
}

/** SVG warnings, minus the expected one per chart label (see the font primer above). */
function svgWarning(message: string): void {
  if (!message.startsWith('SVGElemText: failed to open font')) console.warn('[PixelPrint] chart SVG:', message);
}

/** A text table fitted to its block (fitCrossTable): fixed widths, one line a cell, the rows that fit. */
function placedCrossPdf(f: FittedCross): unknown[] {
  const nCol = f.widths.length;
  const body: unknown[][] = [];
  if (f.colField) body.push([...Array(f.keyCols).fill({ text: '' }), { text: f.colField, colSpan: nCol - f.keyCols, alignment: 'center', bold: true, noWrap: true }, ...Array(Math.max(0, nCol - f.keyCols - 1)).fill({})]);
  body.push(f.heads.map((h, j) => ({ text: h, bold: true, alignment: j >= f.keyCols ? 'right' : 'left' })));
  for (const r of f.rows) body.push(r.map((c) => ({ text: c.text, noWrap: true, alignment: c.right ? 'right' : 'left', ...(c.fill ? { fillColor: c.fill, color: c.ink } : {}) })));
  const rule = {
    hLineColor: () => '#D9E2EC',
    vLineWidth: () => 0,
    hLineWidth: (i: number) => (i === 0 ? 0 : 0.5),
    paddingLeft: () => f.padX,
    paddingRight: () => f.padX,
    paddingTop: () => f.padY,
    paddingBottom: () => f.padY,
  };
  return [
    { table: { headerRows: f.colField ? 2 : 1, widths: f.widths.map((w) => Math.max(1, w - 2 * f.padX)), body, dontBreakRows: true }, layout: rule, fontSize: f.fontSize },
    ...(f.more ? [{ text: `+${f.more.toLocaleString('en-US')} more row${f.more === 1 ? '' : 's'}`, style: 'meta', italics: true, fontSize: 6.5, margin: [0, 1, 0, 0] }] : []),
    ...(f.note ? [{ text: f.note, style: 'meta', italics: true, fontSize: 6.5, noWrap: true, margin: [0, 1, 0, 0] }] : []),
  ];
}

/** A Tableau text or highlight table: column field over its values, row fields down the side, highlight fills. */
function crossTablePdf(t: CrossTable, usableWidth: number): Record<string, unknown> {
  const nRow = Math.max(1, t.rowFields.length);
  const nCol = t.colKeys.length;
  const fontSize = nCol > 10 ? 7.5 : 9;
  const rule = { hLineColor: () => '#D9E2EC', vLineWidth: () => 0, hLineWidth: (i: number) => (i === 0 ? 0 : 0.5), paddingTop: () => 3, paddingBottom: () => 3 };
  const body: unknown[][] = [];
  if (t.colField) body.push([...Array(nRow).fill({ text: '' }), { text: t.colField, colSpan: nCol, alignment: 'center' }, ...Array(nCol - 1).fill({})]);
  body.push([...[...Array(nRow).keys()].map((i) => ({ text: t.rowFields[i] ?? '' })), ...t.colKeys.map((c) => ({ text: c, alignment: 'right' }))]);
  t.rows.forEach((r, ri) =>
    body.push([
      ...[...Array(nRow).keys()].map((i) => ({ text: r.keys[i] ?? '', ...(!t.highlight && ri % 2 === 1 ? { fillColor: '#F5F7FA' } : {}) })),
      ...r.cells.map((c) => ({
        text: c?.text ?? '',
        alignment: isNumericCell(c) ? 'right' : 'left',
        ...(c?.fill ? { fillColor: c.fill, color: c.ink } : !t.highlight && ri % 2 === 1 ? { fillColor: '#F5F7FA' } : {}),
      })),
    ]),
  );
  const auto = nRow + nCol <= 8;
  return {
    stack: [
      { text: t.title, fontSize: 10, bold: true, margin: [0, 0, 0, 4] },
      { table: { headerRows: t.colField ? 2 : 1, widths: auto ? Array(nRow + nCol).fill('auto') : Array(nRow + nCol).fill('*'), body, dontBreakRows: true }, layout: rule, fontSize, ...(auto ? {} : { width: usableWidth }) },
      ...t.notes.map((n) => ({ text: n, style: 'meta', italics: true, margin: [0, 2, 0, 0] })),
    ],
    margin: [0, 0, 0, 12],
  };
}

/** 5c: the sheet's chart above or below its table, or alone ("chart only"). */
function withChart(chart: SheetChart | undefined, usableWidth: number, table: () => unknown[], fitHeight?: number): unknown[] {
  if (!chart) return table();
  if (!chart.model && chart.table) {
    // "Tableau visual from the sheet": a text / highlight table
    const block = crossTablePdf(chart.table, usableWidth);
    if (chart.placement === 'only') return [block];
    return chart.placement === 'below' ? [...table(), { ...block, margin: [0, 8, 0, 0] }] : [block, ...table()];
  }
  if (!chart.model && chart.picture) {
    // "Tableau visual from the sheet": Tableau's own drawing, fitted to the page's width
    const p = chart.picture;
    const width = Math.min(usableWidth, p.width);
    const pictureBlock = {
      stack: [
        ...(fitHeight ? [] : [{ text: p.title, fontSize: 10, bold: true, margin: [0, 0, 0, 1] }]), // the dashboard picture: its heading is above
        { text: ' ', fontSize: 1, lineHeight: 1, color: '#FFFFFF', bold: false, italics: false }, // font primer (G31)
        // fitHeight: the whole picture on the page (the dashboard picture), else the page's width
        p.captured && p.png
          ? { image: `data:image/png;base64,${p.png.base64}`, ...(fitHeight ? { fit: [width, fitHeight] } : { width }), margin: [0, 5, 0, 0] }
          : { svg: p.svg, ...(fitHeight ? { fit: [width, fitHeight] } : { width }), margin: [0, 5, 0, 0], options: { warningCallback: svgWarning } },
        ...p.notes.map((n) => ({ text: n, style: 'meta', italics: true, margin: [0, 2, 0, 0] })),
      ],
      unbreakable: true,
      margin: [0, 0, 0, 12],
    };
    if (chart.placement === 'only') return [pictureBlock];
    return chart.placement === 'below' ? [...table(), { ...pictureBlock, margin: [0, 8, 0, 0] }] : [pictureBlock, ...table()];
  }
  if (!chart.model || !chart.svg) {
    // never lose the data: a chart that couldn't be drawn leaves the table in place
    return [{ text: `Chart not drawn: ${chart.problem ?? 'it could not be built'}`, style: 'meta', italics: true, margin: [0, 0, 0, 8] }, ...table()];
  }
  const m = chart.model;
  const block = {
    stack: [
      { text: m.title, fontSize: 10, bold: true, margin: [0, 0, 0, 1] },
      ...(m.caption ? [{ text: m.caption, style: 'meta' }] : []),
      // Font primer (G31): pdfmake can't open fonts for SVG text in the browser (it passes a
      // file name), so chart labels use the font of the text drawn just before them. This
      // invisible regular-weight character makes that Roboto Regular, never the bold title.
      { text: ' ', fontSize: 1, lineHeight: 1, color: '#FFFFFF', bold: false, italics: false },
      // drawn 1 px = 1 pt at the usable width (src/charts/render.ts), so text keeps its size
      { svg: chart.svg, width: chart.width, margin: [0, 5, 0, 0], options: { warningCallback: svgWarning } },
      ...m.notes.map((n) => ({ text: n, style: 'meta', italics: true, margin: [0, 2, 0, 0] })),
    ],
    unbreakable: true, // title, chart and notes stay on one page
    margin: [0, 0, 0, 12],
  };
  if (chart.placement === 'only') return [block];
  return chart.placement === 'below' ? [...table(), { ...block, margin: [0, 8, 0, 0] }] : [block, ...table()];
}

/**
 * 5f Form layout: one block per record = optional title bar + a grid of label/value pairs
 * (`perLine` pairs per line). A record stays on one page when it fits (unbreakable).
 * Group bands (5a) are headings with a contents entry and bookmark; no repeating header
 * here, so they can carry the entry themselves.
 */
function formBlocks(m: FormModel, usableWidth: number, ctx: ReportContext, sheetIndex: number): unknown[] {
  const brand = ctx.brandColor;
  if (m.recordCount === 0) return [{ text: 'No data for the current filters', italics: true, color: MUTED }];
  // pdfmake adds 4 pt padding left and right of every cell, outside the given widths
  const pairW = (usableWidth - m.perLine * 2 * 8) / m.perLine;
  const longestLabel = Math.max(6, ...m.groups.flatMap((g) => g.records.flatMap((r) => r.fields.map((f) => f.label.length))));
  const labelW = Math.min(pairW * 0.5, Math.max(pairW * 0.25, longestLabel * 8 * 0.55 + 4)); // 8 pt labels
  const widths = Array.from({ length: m.perLine }, () => [labelW, pairW - labelW]).flat();
  const look = (s?: CellStyle) => (s ? { ...(s.color ? { color: s.color } : {}), ...(s.fill ? { fillColor: s.fill } : {}), ...(s.bold ? { bold: true } : {}) } : {});
  const out: unknown[] = [];
  let first = true;
  m.groups.forEach((g, gi) => {
    if (g.band) {
      out.push({
        table: {
          widths: ['*'],
          body: [
            [
              {
                text: [{ text: `${g.band.label}: `, color: MUTED }, { text: g.band.value, bold: true }, { text: `  ·  ${g.band.rows.toLocaleString(REPORT_LOCALE)} records`, color: MUTED }],
                fillColor: tint(brand, 0.88),
                fontSize: 10,
                // contents + bookmark (as for table groups, 5d)
                outline: true,
                outlineParentId: `sheet-${sheetIndex}`,
                outlineText: g.band.value,
                ...(ctx.contents && (ctx.contentsGroups ?? true) ? { tocItem: true, tocMargin: [14, 2, 0, 2], tocStyle: { color: MUTED } } : {}),
              },
            ],
          ],
        },
        layout: 'noBorders',
        margin: [0, gi > 0 ? 8 : 0, 0, 6],
        ...(gi > 0 && m.pageBreak ? { pageBreak: 'before' } : {}),
      });
      if (m.pageBreak) first = true; // the band already started the page
    }
    for (const r of g.records) {
      const lines = formLines(r.fields, m.perLine).map((line) => {
        // a row rule (5b) colours the whole record, labels included
        const recordFill = r.titleStyle?.fill ? { fillColor: r.titleStyle.fill } : {};
        const cells = line.flatMap((f) => [
          { text: f.label, color: MUTED, fontSize: 8, ...recordFill },
          { text: f.text || ' ', fontSize: 9, ...recordFill, ...look(f.style) },
        ]);
        while (cells.length < m.perLine * 2) cells.push({ text: '', ...recordFill } as never);
        return cells;
      });
      const block: unknown[] = [];
      if (r.title !== undefined) {
        block.push({
          table: { widths: ['*'], body: [[{ text: r.title, bold: true, fontSize: 10, color: r.titleStyle?.color ?? brandTextColor(brand), fillColor: r.titleStyle?.fill ?? tint(brand, 0.93) }]] },
          layout: { hLineWidth: (i: number) => (i === 1 ? 1 : 0), vLineWidth: () => 0, hLineColor: () => brand, paddingTop: () => 3, paddingBottom: () => 3 },
        });
      }
      block.push({
        table: { widths, body: lines },
        layout: {
          hLineWidth: (i: number, node: { table: { body: unknown[] } }) => (i === node.table.body.length ? 0.5 : 0),
          vLineWidth: () => 0,
          hLineColor: () => LINE,
          paddingTop: () => 2.5,
          paddingBottom: () => 2.5,
        },
      });
      out.push({ stack: block, unbreakable: true, margin: [0, 0, 0, 10], ...(m.pageBreak && !first ? { pageBreak: 'before' } : {}) });
      first = false;
    }
  });
  return out;
}

function footerLine(ctx: ReportContext, generated: string): string {
  return [ctx.footerText.trim(), `Generated ${generated}`, 'PixelPrint'].filter(Boolean).join(' · ');
}

function keyValueBlock(heading: string, rows: Array<[string, string, boolean]>, emptyText: string): unknown {
  if (rows.length === 0) return { stack: [{ text: heading, style: 'blockHeading' }, { text: emptyText, style: 'meta' }] };
  return {
    stack: [
      { text: heading, style: 'blockHeading' },
      {
        table: {
          widths: ['auto', '*'],
          body: rows.map(([k, v, muted]) => [
            { text: k, color: MUTED },
            { text: v, color: muted ? MUTED : undefined },
          ]),
        },
        layout: {
          hLineWidth: (i: number, node: { table: { body: unknown[] } }) => (i === 0 || i === node.table.body.length ? 0 : 0.5),
          vLineWidth: () => 0,
          hLineColor: () => LINE,
          paddingLeft: (i: number) => (i === 0 ? 0 : 8),
          paddingTop: () => 2,
          paddingBottom: () => 2,
        },
        fontSize: 8,
      },
    ],
  };
}

/**
 * The sheet's table(s). Ungrouped: one table (+ a grand total row when totals are set).
 * Grouped (5a): one table per group = band row "Currency Code: USD · 120 rows" + column
 * headers (both repeat on every page the group spans) + rows + subtotal row; a separate
 * grand total table at the end. Optional page break before every group but the first.
 */
function dataTables(data: SheetData, usableWidth: number, ctx: ReportContext, sheetIndex = 0): unknown[] {
  const g = groupSheet(data);
  const headers = g.columns.map((c) => c.label ?? cleanColumnName(c.name));
  if (headers.length === 0) return [{ text: 'This sheet has no columns.', style: 'meta' }];

  const restyle = (cells: Array<Cell | null>) =>
    cells.map((c) => (c ? { ...c, text: restyleNumber(c.text, c.value, ctx.negatives, ctx.zeroDash) } : c));
  g.groups.forEach((grp) => (grp.totals = restyle(grp.totals)));
  if (g.grand) g.grand = restyle(g.grand);

  const wording = totalWording(g);
  const totalWord = wording.word;
  const allRows = g.groups.flatMap((grp) => grp.rows);
  // as printed (with "Avg " etc.), so the widths below leave room for them
  const totalRows = [...g.groups.map((grp) => grp.totals), ...(g.grand ? [g.grand] : [])].map((t) =>
    t.map((c, i) => (c ? { ...c, text: [wording.prefix(i), c.text].filter(Boolean).join(' ') } : { text: '', value: null })),
  );
  const numeric = g.columns.map((c, i) => !!c.total || allRows.some((r) => typeof r[i]?.value === 'number'));
  const isDate = g.columns.map((c) => c.dataType === 'date' || c.dataType === 'date-time');
  const fontSize = headers.length > 10 ? 6.5 : headers.length > 6 ? 7.5 : 8.5;
  // Widths over every row and total, and shared by all groups so columns line up across tables.
  const widths = columnWidths(headers, { ...data, columns: g.columns, rows: [...allRows, ...totalRows] }, usableWidth, fontSize);

  const headerRow = () => headers.map((h, i) => ({ text: h, style: 'th', alignment: numeric[i] ? 'right' : 'left' }));
  const span = (cell: Record<string, unknown>) => [{ ...cell, colSpan: headers.length }, ...headers.slice(1).map(() => '')];
  // Numbers and dates must never break across lines ("$117,711.7" / "1").
  // 5b: conditional formatting (row rules, cell rules, negatives in red) → pdfmake cell props
  const negativeRed = !!ctx.negativeRed;
  const look = (s: CellStyle | undefined) => (s ? { ...(s.color ? { color: s.color } : {}), ...(s.fill ? { fillColor: s.fill } : {}), ...(s.bold ? { bold: true } : {}) } : {});
  const dataRow = (row: Cell[]) => {
    const rs = rowStyle(g.columns, row);
    return row.map((cell, i) => ({
      text: cell?.text ?? '',
      alignment: numeric[i] ? 'right' : 'left',
      noWrap: numeric[i] || isDate[i],
      ...look(cellStyle(g.columns[i], cell, rs, negativeRed)),
    }));
  };
  const labelCol = totalLabelColumn(g);
  // 6f: `final` = the last total of the sheet (grand total; each group total when there is none);
  // with accounting totals its numbers get a double underline, as on an accountant's page
  const doubleUnderline = { decoration: 'underline', decorationStyle: 'double' };
  const totalRow = (cells: Array<Cell | null>, label: string, final: boolean) =>
    cells.map((cell, i) => ({
      text: i === labelCol ? label : cell?.text ? [wording.prefix(i), cell.text].filter(Boolean).join(' ') : '',
      bold: true,
      alignment: numeric[i] ? 'right' : 'left',
      noWrap: numeric[i],
      // totals take the column's cell rules and red negatives, never row rules
      ...(i === labelCol ? {} : look(cellStyle(g.columns[i], cell, undefined, negativeRed, { scale: false }))),
      ...(final && ctx.accountingTotals && i !== labelCol && cell?.text ? doubleUnderline : {}),
    }));

  const table = (body: unknown[][], headerRows: number, endsWithTotal: boolean, extra: Record<string, unknown> = {}) => ({
    table: { headerRows, dontBreakRows: true, widths, body },
    fontSize,
    margin: [0, 0, 0, 8],
    layout: tableLayout(headerRows, endsWithTotal ? body.length - 1 : -1, ctx.brandColor, themeOf(ctx.theme), !!ctx.accountingTotals),
    ...extra,
  });

  if (!g.groupColumn) {
    const body: unknown[][] = [headerRow()];
    if (allRows.length === 0) body.push(span({ text: 'No data for the current filters', italics: true, color: MUTED }));
    allRows.forEach((r) => body.push(dataRow(r)));
    if (g.grand) body.push(totalRow(g.grand, `Grand ${totalWord.toLowerCase()}`, true));
    return [table(body, 1, !!g.grand)];
  }

  const groupLabel = g.groupColumn.label ?? cleanColumnName(g.groupColumn.name);
  const tables = g.groups.flatMap((grp, gi) => {
    const keyText = grp.key?.text || '(blank)';
    const band = span({
      text: [{ text: `${groupLabel}: `, color: MUTED }, { text: keyText, bold: true }, { text: `  ·  ${grp.rows.length.toLocaleString(REPORT_LOCALE)} rows`, color: MUTED }],
      ...(themeOf(ctx.theme).bandFill ? { fillColor: tint(ctx.brandColor, 0.88) } : { color: brandTextColor(ctx.brandColor) }),
      fontSize: fontSize + 1,
    });
    const body: unknown[][] = [band, headerRow(), ...grp.rows.map(dataRow)];
    if (g.hasTotals) body.push(totalRow(grp.totals, `${totalWord} ${keyText}`, !g.grand));
    // 5d: contents entry + bookmark for the group. Not on the band: it repeats on every page
    // the group spans, and pdfmake would then point at the group's LAST page (and bookmark it
    // twice). An invisible 1 pt marker just above the table instead; doc.pageBreakBefore
    // keeps it on the table's first page. A page break per group goes on the marker.
    const tableId = `grp-${sheetIndex}-${gi}`;
    const anchor = {
      text: `${groupLabel}: ${keyText}`,
      fontSize: 1,
      lineHeight: 1,
      color: '#FFFFFF',
      pixelprintAnchor: tableId,
      outline: true,
      outlineParentId: `sheet-${sheetIndex}`,
      outlineText: keyText,
      ...(ctx.contents && (ctx.contentsGroups ?? true) ? { tocItem: true, tocMargin: [14, 2, 0, 2], tocStyle: { color: MUTED } } : {}),
      ...(g.pageBreakPerGroup && gi > 0 ? { pageBreak: 'before' } : {}),
    };
    return [anchor, table(body, 2, g.hasTotals, { id: tableId })];
  });
  if (g.grand) tables.push(table([totalRow(g.grand, `Grand ${totalWord.toLowerCase()}`, true)], 0, true, { margin: [0, 2, 0, 0] }));
  return tables;
}

function tableLayout(headerRows: number, totalRowIndex: number, brand: string, theme: ReportTheme, accounting = false): unknown {
  return {
    // zebra on data rows only (classic); the total row gets a light brand tint (not in minimal)
    fillColor: (rowIndex: number) =>
      rowIndex === totalRowIndex
        ? theme.headerFill
          ? tint(brand, 0.93)
          : null
        : theme.zebra && rowIndex >= headerRows && (rowIndex - headerRows) % 2 === 1
          ? ZEBRA
          : null,
    hLineWidth: (i: number, node: { table: { body: unknown[] } }) => {
      if (i === totalRowIndex) return 1;
      if (i > 0 && i < headerRows) return 0; // between band and header
      if (i === headerRows && headerRows > 0) return theme.headerFill ? 0 : 1; // minimal: brand rule under the header
      // closing line; none under an accounting total (its double underline closes the table)
      if (i === node.table.body.length) return accounting && totalRowIndex === i - 1 ? 0 : theme.rowLines === 'none' ? 0.5 : 0.4;
      return theme.rowLines === 'all' ? 0.4 : theme.rowLines === 'light' ? 0.3 : 0;
    },
    vLineWidth: () => 0,
    hLineColor: (i: number) => (i === totalRowIndex || (!theme.headerFill && i === headerRows) ? brand : theme.rowLines === 'light' ? '#E9EDF1' : LINE),
    paddingTop: () => theme.padY,
    paddingBottom: () => theme.padY,
  };
}

/** Mix a #RRGGBB colour with white (amount 0..1 of white). */
function tint(hex: string, amount: number): string {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex);
  if (!m) return ZEBRA;
  return '#' + m.slice(1).map((h) => Math.round(parseInt(h, 16) + (255 - parseInt(h, 16)) * amount).toString(16).padStart(2, '0')).join('');
}

/** Share the page width by content length, so short codes stay narrow and descriptions get room. */
function columnWidths(headers: string[], data: SheetData, usableWidth: number, fontSize: number): number[] {
  const charWidth = fontSize * 0.6; // Roboto digits ≈ 0.56 em; a little headroom
  // pdfmake adds 4 pt padding on each side of a cell, outside the given widths.
  const available = usableWidth - headers.length * 8;
  const longest = (i: number) => Math.max(0, ...data.rows.map((r) => r[i]?.text.length ?? 0)); // all rows: one long value is enough to wrap
  const fixed = data.columns.map((c, i) => data.rows.some((r) => typeof r[i]?.value === 'number') || c.dataType.startsWith('date'));

  const wanted = headers.map((h, i) => {
    const headerWord = Math.max(...h.split(/\s+/).map((wd) => wd.length)); // headers may wrap per word
    return Math.min(260, Math.max(longest(i), headerWord, 4) * charWidth + 2);
  });

  // Numbers/dates keep their full width (they can't wrap); text columns share what's left.
  const fixedTotal = wanted.reduce((a, wd, i) => a + (fixed[i] ? wd : 0), 0);
  const textTotal = wanted.reduce((a, wd, i) => a + (fixed[i] ? 0 : wd), 0);
  const textScale = textTotal > 0 ? Math.max(0.2, (available - fixedTotal) / textTotal) : 1;
  const widths = wanted.map((wd, i) => (fixed[i] ? wd : wd * textScale));

  // Still too wide (many numeric columns)? Shrink everything proportionally.
  const total = widths.reduce((a, b) => a + b, 0);
  const scale = total > available ? available / total : textTotal > 0 ? 1 : available / total;
  return widths.map((wd) => Math.floor(wd * scale * 100) / 100);
}
