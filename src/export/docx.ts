import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  Packer,
  PageNumber,
  PageOrientation,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableOfContents,
  TableRow,
  TabStopType,
  TextRun,
  UnderlineType,
  VerticalAlignTable,
  WidthType,
  type ISectionOptions,
} from 'docx';
import { TextWatermark } from 'docx/watermarks';
import { ChartRun, type ChartRunOptions } from 'docx/charts';
import { axisMaxAbs, officeLabelFormat, officeNumberFormat, panelModels, panelScales, scaleTop, type ChartModel, type SheetChart } from '../charts/model';
import { fingerprint, formatGenerated, REPORT_LOCALE, type ReportContext } from '../report/context';
import { decodeLogo, fitLogo } from '../report/logo';
import { buildFormModel, buildSheetModel, formLines, shareWidths, type FormModel, type ModelCell, type SheetModel } from '../report/model';
import { themeOf } from '../report/theme';
import { brandTextColor, contrastText } from '../report/template';
import type { SheetData } from '../tableau/sheets';
import type { PdfOptions } from './pdf';
import { preparePictures, withChartImageFallback, type ChartImages, type ChartPng } from './chartImage';
import { isNumericCell, type CrossTable } from '../charts/crossTable';
import { placeTreemapsDocx, treemapMarker, treemapsOf } from './officeTreemap';
import type { ChartPicture } from '../charts/model';
import { HeightRule, LineRuleType } from 'docx';
import { FRAME, FRAME_PAD, fitCrossTable, fitHeader, fitText, HEAD_PT, placedCharts, placedContents, type Box, type PlacedItem, type PlacedPage, type PlacedPlan } from './placed';
import { gridWidths } from './placedTable';
import type { PageGeometry } from '../builder/model';
import { styleNumbers } from '../report/model';
import { cleanColumnName } from '../report/columns';
import { cellStyle, rowStyle } from '../report/conditional';
import { DEFAULT_TABLE_SIZE, TABLE_FONTS, tableLook, type TableFont } from '../report/tableStyle';

// Phase 5e: the report as an editable Word document (≈ Power BI paginated → Word export).
// Same content and decisions as the PDF: cover, contents, one section per sheet with its
// filters, the table (header row repeats on every page), groups, totals, rule colours,
// watermark. Word fills in the table of contents itself (it asks to update fields on open).

export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const MUTED = '7B8794';
const LINE = 'D9E2EC';
const ZEBRA = 'F5F7FA';
const FONT = 'Calibri';
// page sizes in twips (1/1440 inch), portrait
const PAGE: Record<PdfOptions['pageSize'], [number, number]> = { A4: [11906, 16838], LETTER: [12240, 15840], LEGAL: [12240, 20160] };
const MARGIN = 720; // 0.5 inch

/**
 * Charts are native Word charts (editable: right-click → Edit Data). One that can't be written
 * natively goes in as a picture of the same chart instead (src/export/chartImage.ts).
 */
export async function buildDocx(ctx: ReportContext, sheets: SheetData[], options: PdfOptions): Promise<Blob> {
  await preparePictures(sheets); // "Tableau visual from the sheet" pictures
  treemapsOf(sheets); // numbers the treemaps for their placeholder pictures
  const layout = docxLayout(ctx, sheets, options);
  const models = layout.items.flatMap((it) => (it.chart?.model ? [it.chart.model] : []));
  const width = Math.round(layout.usable * PX_PER_TWIP);
  return withChartImageFallback(models, () => ({ width, plotHeight: Math.round(width * 0.42) }), (images, failed) => buildDocxOnce(ctx, sheets, layout, images, failed));
}

type DocxItem = { chart?: SheetChart; form?: FormModel; table?: SheetModel };
interface DocxLayout {
  items: DocxItem[];
  landscape: boolean;
  w: number;
  h: number;
  usable: number;
}

function docxLayout(ctx: ReportContext, sheets: SheetData[], options: PdfOptions): DocxLayout {
  // 5f: a sheet is either a table or a form (label/value blocks)
  // 5c-3: a sheet's chart travels with it (built from all its rows before the column settings)
  const items: DocxItem[] = sheets.map((s) =>
    s.layout?.form ? { chart: s.chart, form: buildFormModel(s, ctx) } : { chart: s.chart, table: buildSheetModel(s, ctx) },
  );
  // a sheet printed as a chart only has no table, so its columns don't turn the page (as the PDF)
  const chartOnly = (it: (typeof items)[number]) => it.chart?.placement === 'only' && (!!it.chart.model || !!it.chart.picture || !!it.chart.table);
  const maxCols = Math.max(1, ...items.map((it) => (it.table && !chartOnly(it) ? it.table.headers.length : 0)));
  const landscape = options.orientation === 'landscape' || (options.orientation === 'auto' && maxCols > 6);
  const [w, h] = PAGE[options.pageSize];
  const usable = (landscape ? h : w) - 2 * MARGIN;
  return { items, landscape, w, h, usable };
}

async function buildDocxOnce(ctx: ReportContext, sheets: SheetData[], layout: DocxLayout, images: ChartImages, failed: Set<ChartModel>): Promise<Blob> {
  const { items, landscape, w, h, usable } = layout;
  const { brand, ink, logo, generated, page, watermark, header, footer } = docxDecor(ctx, landscape, w, h, usable);
  const sections: ISectionOptions[] = [];
  if (ctx.coverPage) {
    // own section without header/footer (no page number on the cover); watermark kept
    sections.push({
      properties: { page },
      headers: { default: new Header({ children: watermark }) },
      children: coverChildren(ctx, generated, logo, brand, usable),
    });
  }
  const body: Array<Paragraph | Table | TableOfContents> = [];
  if (ctx.contents) {
    body.push(heading('Contents', ink, 32, false));
    body.push(new TableOfContents('Contents', { hyperlink: true, headingStyleRange: ctx.contentsGroups ?? true ? '1-2' : '1-1' }));
    body.push(new Paragraph({ text: '', pageBreakBefore: false }));
  }
  items.forEach((it, i) => {
    const newPage = i > 0 || !!ctx.contents;
    const sheet = it.form ? formChildren(ctx, it.form, generated, brand, usable, newPage) : sheetChildren(ctx, it.table!, generated, brand, usable, newPage);
    body.push(...withChart(sheet, it.chart, usable, images, failed));
  });
  sections.push({ properties: { page }, headers: { default: header }, footers: { default: footer }, children: body });
  return packDocx(ctx, sheets, sections, ink, items.some((it) => it.chart?.model?.series.some((s) => s.kind === 'area')));
}

/** The page, the running header (logo, title, watermark) and footer (text, page X of Y). */
function docxDecor(ctx: ReportContext, landscape: boolean, w: number, h: number, usable: number, margins?: { top: number; bottom: number; left: number; right: number }) {
  const brand = hex(ctx.brandColor); // fills, rules, watermark
  const ink = hex(brandTextColor(ctx.brandColor)); // brand-coloured text, readable for light colours
  const logo = logoImage(ctx.logo);
  const generated = formatGenerated(ctx);

  const page = {
    size: { width: w, height: h, orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
    margin: { ...(margins ?? { top: MARGIN + 360, bottom: MARGIN + 240, left: MARGIN, right: MARGIN }), header: 360, footer: 360 },
  };
  const watermark = ctx.watermark
    ? [new Paragraph({ children: [new TextWatermark({ text: ctx.watermark, color: brand, opacity: 0.12, bold: true })] })]
    : [];
  const header = new Header({
    children: [
      ...watermark,
      new Paragraph({
        children: [
          new ImageRun({ type: logo.type, data: logo.data, transformation: logo.small }),
          new TextRun({ text: `  ${ctx.title}`, bold: true, color: ink, size: 18, font: FONT }),
        ],
      }),
    ],
  });
  const footer = new Footer({
    children: [
      new Paragraph({
        tabStops: [{ type: TabStopType.RIGHT, position: usable }],
        children: [
          new TextRun({ text: [ctx.footerText.trim(), `Generated ${generated}`, 'PixelPrint'].filter(Boolean).join(' · '), size: 14, color: MUTED, font: FONT }),
          new TextRun({ children: ['\tPage ', PageNumber.CURRENT, ' of ', PageNumber.TOTAL_PAGES], size: 16, color: MUTED, font: FONT }),
        ],
      }),
    ],
  });

  return { brand, ink, logo, generated, page, watermark, header, footer };
}

/** The document: styles, sections; editable treemaps and see-through areas patched in. */
async function packDocx(ctx: ReportContext, sheets: SheetData[], sections: ISectionOptions[], ink: string, hasAreas: boolean): Promise<Blob> {
  const doc = new Document({
    creator: 'PixelPrint',
    title: ctx.title,
    subject: ctx.filters.filter((f) => !f.isAll).map((f) => `${f.field}: ${f.description}`).join(' | ') || 'No filters',
    description: fingerprint(ctx, sheets.map((s) => ({ sheet: s.sheet, rows: s.rows.length }))),
    // Word computes the table of contents' page numbers; it asks to update fields on open
    features: ctx.contents ? { updateFields: true } : undefined,
    styles: {
      default: { document: { run: { font: FONT, size: 18 } } },
      paragraphStyles: [
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 26, bold: true, color: '1F2933', font: FONT }, paragraph: { spacing: { before: 60, after: 60 } } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 19, bold: true, color: ink, font: FONT }, paragraph: { spacing: { before: 160, after: 40 }, keepNext: true } },
      ],
    },
    sections,
  });
  let blob = await Packer.toBlob(doc);
  // treemaps: Tableau's picture becomes the fallback of an editable Office treemap
  const treemaps = treemapsOf(sheets);
  if (treemaps.length > 0) {
    const { default: JSZip } = await import('jszip');
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    await placeTreemapsDocx(zip, treemaps);
    blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: DOCX_MIME });
  }
  // 5c-3: docx draws areas solid, so in a split chart the last area hides the others. Give each
  // area series' fill some transparency, as the PDF and PowerPoint have (G38)
  if (!hasAreas) return blob;
  return seeThroughAreas(blob);
}

// ---------- the report builder's pages: each page a borderless grid table ----------

/**
 * The builder's layout in Word: the page's usable area is the PDF's (same margins), and each
 * page is a borderless table on the 12-column grid. Visuals side by side share a table row
 * (as tall as they are on the page); visuals stacked in the same columns share a cell. Native
 * Word charts, Tableau's pictures, tables with the rows that fit (the rest on the
 * continuation pages the plan added).
 */
export async function buildDocxPlaced(ctx: ReportContext, plan: PlacedPlan): Promise<Blob> {
  const sheets = plan.pages.flatMap((p) => p.items.map((i) => i.data));
  await preparePictures(sheets);
  treemapsOf(sheets);
  const charts = placedCharts(plan);
  const sizes = new Map(charts.map(({ model, item }) => [model, { width: Math.round((item.box.width * 96) / 72), plotHeight: Math.max(110, Math.round(((item.box.height - HEAD_PT - 34) * 96) / 72)) }] as const));
  return withChartImageFallback(
    charts.map((c) => c.model),
    (m) => sizes.get(m) ?? { width: 600, plotHeight: 300 },
    (images, failed) => buildDocxPlacedOnce(ctx, plan, sheets, images, failed),
  );
}

async function buildDocxPlacedOnce(ctx: ReportContext, plan: PlacedPlan, sheets: SheetData[], images: ChartImages, failed: Set<ChartModel>): Promise<Blob> {
  const g = plan.geometry;
  const twips = (pt: number) => Math.round(pt * 20);
  const usable = twips(g.usable.width);
  const { brand, ink, logo, generated, page, watermark, header, footer } = docxDecor(ctx, g.landscape, twips(g.landscape ? g.height : g.width), twips(g.landscape ? g.width : g.height), usable, {
    top: twips(g.usable.y),
    bottom: twips(g.height - g.usable.y - g.usable.height),
    left: twips(g.usable.x),
    right: twips(g.width - g.usable.x - g.usable.width),
  });
  const sections: ISectionOptions[] = [];
  const skip = !!ctx.watermarkSkipFront;
  if (ctx.coverPage) sections.push({ properties: { page }, headers: { default: new Header({ children: skip ? [] : watermark }) }, children: coverChildren(ctx, generated, logo, brand, usable) });
  const body: Array<Paragraph | Table> = [];
  if (ctx.contents) {
    // every visual and its page (Word numbers the cover too)
    const contents: Paragraph[] = [heading('Contents', ink, 32, false)];
    for (const e of placedContents(plan, 1 + (ctx.coverPage ? 1 : 0) + 1, ctx.contentsGroups ?? true)) {
      contents.push(new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: usable }], indent: e.group ? { left: 360 } : undefined, spacing: { before: 40, after: 40 }, children: [new TextRun({ text: e.title, size: e.group ? 18 : 20, color: e.group ? MUTED : undefined, font: FONT }), new TextRun({ text: `\t${e.page}`, size: 20, color: MUTED, font: FONT })] }));
    }
    if (skip) {
      // a section of its own, whose header has no watermark
      const plain = docxDecor({ ...ctx, watermark: '' }, g.landscape, twips(g.landscape ? g.height : g.width), twips(g.landscape ? g.width : g.height), usable);
      sections.push({ properties: { page }, headers: { default: plain.header }, footers: { default: footer }, children: contents });
    } else body.push(...contents);
  }
  // Word puts a paragraph between tables (and after the last one): a 1 pt one, so a page's layout,
  // as tall as the page, still fits on it (a full line pushed it to the next page, leaving blank pages)
  const thin = (pageBreakBefore: boolean) => new Paragraph({ pageBreakBefore, spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT }, run: { size: 2 }, children: [] });
  plan.pages.forEach((pg, i) => {
    if (i > 0 || (ctx.contents && !skip)) body.push(thin(true));
    body.push(placedPageTable(ctx, pg, g, ink, images, failed));
  });
  body.push(thin(false));
  sections.push({ properties: { page }, headers: { default: header }, footers: { default: footer }, children: body });
  return packDocx(ctx, sheets, sections, ink, sheets.some((d) => d.chart?.model?.series.some((s) => s.kind === 'area')));
}

/** Points kept free at the foot of a Word page (the 1 pt paragraphs around its layout table, rounding). */
const PAGE_SLACK_PT = 4;

/**
 * "Borders around visuals" in Word: the visual in a one-cell table with a light border, `height` points tall
 * (Word draws a table's border with square corners: it has no rounded ones), then a 1 pt paragraph (Word needs one
 * after a table in a cell).
 */
function framedDocx(children: Array<Paragraph | Table>, width: number, height: number): Array<Paragraph | Table> {
  const line = { style: BorderStyle.SINGLE, size: Math.round(FRAME.width * 8), color: FRAME.color.slice(1) };
  const pad = FRAME_PAD * 20;
  return [
    new Table({
      rows: [new TableRow({ height: { value: Math.max(240, Math.round((height - 2) * 20)), rule: HeightRule.ATLEAST }, cantSplit: true, children: [new TableCell({ width: { size: width, type: WidthType.DXA }, margins: { top: pad, bottom: pad, left: pad, right: pad }, children: [...children, new Paragraph({ spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT }, run: { size: 2 }, children: [] })] })] })],
      columnWidths: [width],
      width: { size: width, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: { top: line, bottom: line, left: line, right: line, insideHorizontal: line, insideVertical: line },
    }),
    new Paragraph({ spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT }, run: { size: 2 }, children: [] }),
  ];
}

/** One page: bands of visuals that share vertical space, as rows of a 12-column borderless table. */
function placedPageTable(ctx: ReportContext, pg: PlacedPage, g: PageGeometry, ink: string, images: ChartImages, failed: Set<ChartModel>): Table {
  const colW = (g.usable.width / 12) * 20; // twips
  const toCol = (x: number) => Math.round(((x - g.usable.x) / g.usable.width) * 12);
  const none = { style: BorderStyle.NONE, size: 0, color: 'auto' };
  // each item's grid columns and its top / bottom (points); the page keeps a few points free at
  // its foot for the paragraphs Word puts around tables (else the last row moves to a page of its own)
  const foot = g.usable.y + g.usable.height - PAGE_SLACK_PT;
  const clip = (b: Box): Box => (b.y + b.height > foot ? { ...b, height: Math.max(12, foot - b.y) } : b);
  // a visual with a border takes its border's room (its content is inside it)
  const items = pg.items
    .map((it0) => ({ ...it0, box: clip(it0.box), ...(it0.frame ? { frame: clip(it0.frame) } : {}) }))
    .map((it) => {
      const b = it.frame ?? it.box;
      return { it, c0: Math.max(0, toCol(b.x - 4)), c1: Math.min(12, toCol(b.x + b.width + 4)), top: b.y, bottom: b.y + b.height };
    });
  // bands: items whose vertical ranges overlap (transitively)
  const sorted = [...items].sort((a, b) => a.top - b.top);
  const bands: Array<typeof items> = [];
  for (const x of sorted) {
    const band = bands.find((b) => b.some((y) => x.top < y.bottom - 1 && y.top < x.bottom - 1));
    if (band) band.push(x);
    else bands.push([x]);
  }
  const rows: TableRow[] = [];
  let cursor = g.usable.y;
  const emptyCell = (span: number) => new TableCell({ width: { size: Math.round(colW * span), type: WidthType.DXA }, columnSpan: span > 1 ? span : undefined, borders: { top: none, bottom: none, left: none, right: none }, children: [new Paragraph({ children: [] })] });
  for (const band of bands) {
    const top = Math.min(...band.map((b) => b.top));
    const bottom = Math.max(...band.map((b) => b.bottom));
    if (top - cursor > 4) rows.push(new TableRow({ height: { value: Math.round((top - cursor) * 20), rule: HeightRule.EXACT }, children: [emptyCell(12)] }));
    // cells: items whose columns overlap share one (stacked top to bottom)
    const groups: Array<{ c0: number; c1: number; members: typeof items }> = [];
    for (const x of [...band].sort((a, b) => a.c0 - b.c0)) {
      const grp = groups.find((gr) => x.c0 < gr.c1 && gr.c0 < x.c1);
      if (grp) {
        grp.members.push(x);
        grp.c0 = Math.min(grp.c0, x.c0);
        grp.c1 = Math.max(grp.c1, x.c1);
      } else groups.push({ c0: x.c0, c1: x.c1, members: [x] });
    }
    groups.sort((a, b) => a.c0 - b.c0);
    const cells: TableCell[] = [];
    let col = 0;
    for (const grp of groups) {
      if (grp.c0 > col) cells.push(emptyCell(grp.c0 - col));
      const span = Math.max(1, grp.c1 - grp.c0);
      const width = Math.round(colW * span) - 140; // the cell's margins
      const children: Array<Paragraph | Table> = [];
      let y = top;
      for (const m of grp.members.sort((a, b) => a.top - b.top)) {
        if (m.top - y > 4) children.push(new Paragraph({ spacing: { before: Math.round((m.top - y) * 20), after: 0 }, children: [] }));
        if (m.it.frame) children.push(...framedDocx(placedChildren(ctx, m.it, width - 2 * FRAME_PAD * 20 - 30, ink, images, failed), width, m.bottom - m.top));
        else children.push(...placedChildren(ctx, m.it, width, ink, images, failed));
        y = m.bottom;
      }
      cells.push(new TableCell({ width: { size: Math.round(colW * span), type: WidthType.DXA }, columnSpan: span > 1 ? span : undefined, borders: { top: none, bottom: none, left: none, right: none }, margins: { left: 70, right: 70, top: 0, bottom: 0 }, children }));
      col = grp.c0 + span;
    }
    if (col < 12) cells.push(emptyCell(12 - col));
    rows.push(new TableRow({ height: { value: Math.round((bottom - top) * 20), rule: HeightRule.ATLEAST }, cantSplit: true, children: cells }));
    cursor = bottom;
  }
  if (!rows.length) rows.push(new TableRow({ children: [emptyCell(12)] }));
  return new Table({
    rows,
    columnWidths: Array(12).fill(Math.round(colW)),
    width: { size: Math.round(colW * 12), type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none },
  });
}

/** A placed visual in its cell: its heading, then the table, chart or picture, `width` twips wide. */
function placedChildren(ctx: ReportContext, it: PlacedItem, width: number, ink: string, images: ChartImages, failed: Set<ChartModel>): Array<Paragraph | Table> {
  if (it.kind === 'text') return textDocx(it.text!);
  const title = it.continued ? `${it.title} (continued)` : it.title;
  const rows = it.kind === 'table' && it.rowsText ? `   ${it.rowsText}` : '';
  const head = new Paragraph({ keepNext: true, spacing: { before: 0, after: 60 }, children: [new TextRun({ text: title, bold: true, size: 18, color: ink, font: FONT }), ...(rows ? [new TextRun({ text: rows, size: 14, color: MUTED, font: FONT })] : [])] });
  const hPx = Math.round(((it.box.height - HEAD_PT - 6) * 96) / 72);
  const wPx = Math.round(width * PX_PER_TWIP);
  const picture = (png: { data: Uint8Array; width: number; height: number }, name: string, marker = '') => {
    const k = Math.min(wPx / png.width, hPx / png.height);
    return new Paragraph({ children: [new ImageRun({ type: 'png', data: png.data, transformation: { width: Math.round(png.width * k), height: Math.round(png.height * k) }, altText: { name, description: `Chart: ${name}${marker}`, title: name } })] });
  };
  if (it.kind === 'note') return [head, note(it.note ?? '')];
  if (it.kind === 'table') return [head, placedTableDocx(ctx, it, width)];
  const chart = it.data.chart!;
  if (!chart.model && chart.table) return [head, ...placedCrossDocx(chart.table, width / 20, it.box.height - HEAD_PT - 6)];
  if (!chart.model && chart.picture?.png) {
    const pic = chart.picture;
    const native = pic.pie || pic.scatter ? shapeChartRun(pic, width) : undefined;
    return [head, native ? new Paragraph({ children: [native] }) : picture(pic.png!, pic.title, pic.treemap ? ' ' + treemapMarker(pic.treemap.key!) : '')];
  }
  const m = chart.model;
  if (!m) return [head, note(`Chart not drawn: ${chart.problem ?? 'it could not be built'}`)];
  const png = images.get(m);
  if (png) return [head, picture(png, m.title)];
  const fitted = { ...m, height: Math.max(90, Math.round(((hPx - 20) * 72) / 96)) };
  const panels = fitted.panels ? panelModels(fitted) : undefined;
  const labelled = fitted.labels && Math.max(...(panels ?? [fitted]).map((p) => p.categories.length * p.series.length)) <= MAX_LABELLED_POINTS;
  try {
    return [head, ...(panels ? panelTable(fitted, panels, width, labelled, false) : [new Paragraph({ children: [new ChartRun(chartOptions(fitted, width, labelled))] })])];
  } catch (err) {
    failed.add(m); // drawn again as a picture
    return [head, note(`The chart couldn't be drawn in Word: ${err instanceof Error ? err.message : String(err)}`)];
  }
}

/** A text box: a Word paragraph per paragraph (alignment, a bullet), runs bold / italic / underlined / coloured. */
function textDocx(t: NonNullable<PlacedItem['text']>): Paragraph[] {
  const size = Math.round(t.size * 2); // half-points
  return t.paragraphs.map(
    (p) =>
      new Paragraph({
        alignment: p.align === 'center' ? AlignmentType.CENTER : p.align === 'right' ? AlignmentType.RIGHT : AlignmentType.LEFT,
        spacing: { before: 0, after: 40 },
        ...(p.bullet ? { indent: { left: 280, hanging: 200 } } : {}),
        children: [
          ...(p.bullet ? [new TextRun({ text: '•\t', size, font: FONT })] : []),
          ...p.runs.map((r) => new TextRun({ text: r.text, bold: r.bold, italics: r.italic, ...(r.underline ? { underline: {} } : {}), color: r.color ? hex(r.color) : undefined, size, font: FONT })),
        ],
      }),
  );
}

/**
 * A placed table's lines on this page: the column header (not for a Form), group bands, rows,
 * group and grand totals, or a Form's record headings and label/value pairs, in the report's
 * table style, number style, rules and colour scales, and the table's own look (font, text size,
 * colours, stripes) when it has one.
 *
 * Word never moves a line to another page by itself here: each page's table holds the slice the
 * plan gave it, in a cell as tall as the PDF's box. So every line stays within the plan's row
 * height (TableGrid.metrics): text cut to one line, headers to two, padding scaled with the size.
 * A table without a style keeps Word's natural row heights, as it always had (they stay under the
 * plan's). A styled one gets fixed rows of that same natural height (one line, or two for the
 * header, never more than the plan's): its text is cut with an average character width, and in a
 * wider font (Times bold, the "…") a cut text can still wrap to a second line, which would make
 * the row taller, push the table past its box and move the page breaks; at a fixed height the
 * extra line is hidden instead. Not the plan's full height: the page's cell is a few points
 * shorter than the plan's box (PAGE_SLACK_PT), so rows that tall would not fit it.
 */
function placedTableDocx(ctx: ReportContext, it: PlacedItem, width: number): Table {
  const grid = it.grid!;
  const lines = grid.lines.slice(it.lineFrom ?? 0, it.lineTo ?? grid.lines.length);
  const theme = themeOf(ctx.theme);
  const look = tableLook(grid.style, theme, ctx.brandColor);
  const m = grid.metrics;
  const k = m.fontSize / DEFAULT_TABLE_SIZE; // today's paddings and minimum column were for 7.5 pt
  const size = Math.round(m.fontSize * 2); // half-points
  const font = TABLE_FONTS[look.font].office;
  // the end-of-cell marks follow the text only for a styled table, so one without stays as it was
  const own = { font, mark: look.styled, middle: look.styled };
  // a styled table's row: its lines at Word's line height, the cell's padding and a point for the
  // rules, at most the plan's height (twips, rounded down)
  const lineEm = LINE_EM[look.font];
  const exact = (planPt: number, lines: number, fontSize: number, padTw: number, rulePt = 0) =>
    look.styled ? { height: { value: Math.floor(Math.min(planPt, lines * lineEm * fontSize + (2 * padTw) / 20 + rulePt + 1) * 20), rule: HeightRule.EXACT } } : {};
  const pad = { body: Math.round(10 * k), band: Math.round(20 * k), head: Math.round(30 * k) };
  const widths = gridWidths(grid, width, 500 * k).map((w) => Math.floor(w));
  const cols = widths.length;
  const total = widths.reduce((a, b) => a + b, 0);
  const ink = hex(brandTextColor(ctx.brandColor));
  const headFill = look.headFill ? hex(look.headFill) : undefined;
  const rows: TableRow[] = [];
  if (grid.headers) {
    rows.push(
      new TableRow({
        tableHeader: true,
        ...exact(m.headerPt, 2, m.fontSize, pad.head, headFill ? 0 : 1.5),
        children: grid.headers.map((h, i) =>
          cell(fitHeader(h, (widths[i] - 140) / 20, m.fontSize, m.charEm), widths[i], {
            ...own,
            align: grid.numeric[i] ? 'right' : 'left',
            bold: true,
            size,
            fill: headFill,
            color: hex(look.headText),
            bottomRule: headFill ? undefined : hex(ctx.brandColor),
            padY: pad.head,
          }),
        ),
      }),
    );
  }
  for (const l of lines) {
    if (l.kind === 'band' || l.kind === 'title') {
      // group bands and record headings keep the brand's colours; only the font and size are the table's
      // (a record heading was always 7.5 pt in Word: it takes the larger title size only once styled)
      const band = l.kind === 'band';
      const fontSize = band || !look.styled ? m.fontSize : m.titleSize;
      const fill = band ? (theme.bandFill ? tintHex(ctx.brandColor, 0.88) : undefined) : hex(l.style?.fill ?? '') || tintHex(ctx.brandColor, 0.93);
      const text = fitText(l.text, (total - 140) / 20, fontSize, m.charEm, true);
      rows.push(new TableRow({ cantSplit: true, ...exact(m.rowPt, 1, fontSize, pad.band), children: [cell(text, total, { ...own, span: cols, bold: true, size: Math.round(fontSize * 2), fill, color: !band && l.style?.color ? hex(l.style.color) : ink, padY: pad.band })] }));
    } else {
      const isTotal = l.role === 'total' || l.role === 'grand';
      rows.push(
        new TableRow({
          cantSplit: true,
          ...exact(m.rowPt, 1, m.fontSize, pad.body),
          children: l.cells.map((c, i) =>
            cell(fitText(c.text, (widths[i] - 140) / 20, m.fontSize, m.charEm, !!c.style?.bold || isTotal), widths[i], {
              ...own,
              align: c.align,
              size,
              bold: !!c.style?.bold || isTotal,
              // a rule's colour first, then a Form's muted labels, then the table's text colour
              color: c.style?.color ? hex(c.style.color) : c.label ? MUTED : look.text ? hex(look.text) : undefined,
              fill: c.style?.fill ? hex(c.style.fill) : l.stripe && look.stripes ? ZEBRA : undefined,
              topRule: isTotal ? LINE : undefined,
              doubleUnderline: !!c.doubleUnderline,
              padY: pad.body,
            }),
          ),
        }),
      );
    }
  }
  if (!rows.length) rows.push(new TableRow({ children: [cell('', width, {})] }));
  return table(rows, widths, grid.form ? 'none' : theme.rowLines);
}

/** A line's height in Word, in em: the table fonts' ascent + descent (Calibri's is the tallest). */
const LINE_EM: Record<TableFont, number> = { sans: 1.2207, serif: 1.15, mono: 1.1328 };

/** In every chart part, each area series' fill gets an alpha: 35 % when there are several, 50 % alone. */
async function seeThroughAreas(blob: Blob): Promise<Blob> {
  const { default: JSZip } = await import('jszip');
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  for (const name of Object.keys(zip.files).filter((n) => /^word\/charts\/chart\d+\.xml$/.test(n))) {
    const xml = await zip.file(name)!.async('string');
    const patched = xml.replace(/<c:areaChart>[\s\S]*?<\/c:areaChart>/g, (group) => {
      const alpha = (group.match(/<c:ser>/g) ?? []).length > 1 ? 35000 : 50000;
      // the series' own fill comes right after its name (<c:tx>); labels and lines are left alone
      return group.replace(/(<\/c:tx><c:spPr><a:solidFill><a:srgbClr val="[0-9A-Fa-f]{6}")\/>/g, `$1><a:alpha val="${alpha}"/></a:srgbClr>`);
    });
    if (patched !== xml) zip.file(name, patched);
  }
  return zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: DOCX_MIME });
}

function coverChildren(ctx: ReportContext, generated: string, logo: Logo, brand: string, usable: number): Paragraph[] {
  const note = (ctx.coverNote ?? '').trim();
  return [
    new Paragraph({ border: { top: { style: BorderStyle.SINGLE, size: 36, color: brand, space: 1 } }, spacing: { before: 600, after: 800 }, children: [] }),
    new Paragraph({ spacing: { after: 600 }, children: [new ImageRun({ type: logo.type, data: logo.data, transformation: logo.large })] }),
    new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: ctx.title, bold: true, size: 60, color: hex(brandTextColor(ctx.brandColor)), font: FONT })] }),
    ...(ctx.subtitle ? [new Paragraph({ spacing: { after: 160 }, children: [new TextRun({ text: ctx.subtitle, size: 30, color: MUTED, font: FONT })] })] : []),
    ...note.split(/\r?\n/).filter(Boolean).map((line, i) => new Paragraph({ spacing: { before: i === 0 ? 400 : 0, after: 60 }, children: [new TextRun({ text: line, size: 22, font: FONT })] })),
    new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE, space: 1 } }, spacing: { before: 600, after: 160 }, indent: { right: usable - 3200 }, children: [] }),
    new Paragraph({ children: [new TextRun({ text: `Generated ${generated}`, size: 18, color: MUTED, font: FONT })] }),
    new Paragraph({ children: [new TextRun({ text: 'PixelPrint', size: 18, color: MUTED, font: FONT })] }),
  ];
}

/** Report title, sheet heading (Heading 1, in the contents), "Generated …", filters, parameters. */
function sheetHead(
  ctx: ReportContext,
  info: { title: string; count: number; filters: SheetModel['filters']; noFiltersText: string },
  generated: string,
  ink: string, // brand text colour (brandTextColor)
  usable: number,
  newPage: boolean,
): Array<Paragraph | Table> {
  return [
    new Paragraph({ pageBreakBefore: newPage, children: [new TextRun({ text: ctx.title, bold: true, size: 32, color: ink, font: FONT })] }),
    ...(ctx.subtitle ? [new Paragraph({ children: [new TextRun({ text: ctx.subtitle, size: 20, color: MUTED, font: FONT })] })] : []),
    new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: info.title })] }),
    new Paragraph({ children: [new TextRun({ text: `Generated ${generated} · ${info.count.toLocaleString(REPORT_LOCALE)} rows`, size: 16, color: MUTED, font: FONT })] }),
    blockHeading('Filters applied', ink),
    ...(info.filters.length
      ? [keyValueTable(info.filters.map((f) => [f.field, f.value, f.muted]), usable)]
      : [new Paragraph({ children: [new TextRun({ text: info.noFiltersText, size: 16, color: MUTED, font: FONT })] })]),
    ...(ctx.parameters.length ? [blockHeading('Parameters', ink), keyValueTable(ctx.parameters.map((p) => [p.name, p.value, false]), usable)] : []),
    new Paragraph({ text: '' }),
  ];
}

/**
 * 5f Form layout: per record an optional title bar + a borderless grid of label/value pairs.
 * Group bands are Heading 2 (in the contents). "One record per page" = page break before each.
 */
function formChildren(ctx: ReportContext, m: FormModel, generated: string, brand: string, usable: number, newPage: boolean): SheetBlocks {
  const head = sheetHead(ctx, { title: m.title, count: m.recordCount, filters: m.filters, noFiltersText: m.noFiltersText }, generated, hex(brandTextColor(ctx.brandColor)), usable, newPage);
  const out: Array<Paragraph | Table> = [];
  if (m.recordCount === 0) return { head, content: [new Paragraph({ children: [new TextRun({ text: 'No data for the current filters', italics: true, color: MUTED })] })] };
  const pairW = Math.floor(usable / m.perLine);
  const longest = Math.max(6, ...m.groups.flatMap((g) => g.records.flatMap((r) => r.fields.map((f) => f.label.length))));
  const labelW = Math.round(Math.min(pairW * 0.5, Math.max(pairW * 0.25, longest * 90 + 200))); // ≈ 90 twips per 8 pt character
  const widths = Array.from({ length: m.perLine }, () => [labelW, pairW - labelW]).flat();
  let first = true;
  m.groups.forEach((g, gi) => {
    if (g.band) {
      out.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_2,
          pageBreakBefore: m.pageBreak && gi > 0,
          shading: { type: ShadingType.CLEAR, fill: tintHex(ctx.brandColor, 0.88), color: 'auto' },
          children: [new TextRun({ text: `${g.band.label}: `, color: MUTED, bold: false }), new TextRun({ text: g.band.value })],
        }),
      );
      if (m.pageBreak) first = true;
    }
    for (const r of g.records) {
      const fill = r.titleStyle?.fill ? hex(r.titleStyle.fill) : undefined; // a row rule colours the whole record
      if (r.title !== undefined) {
        out.push(
          new Paragraph({
            keepNext: true,
            pageBreakBefore: m.pageBreak && !first,
            spacing: { before: 160, after: 40 },
            shading: { type: ShadingType.CLEAR, fill: fill ?? tintHex(ctx.brandColor, 0.93), color: 'auto' },
            border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: brand, space: 1 } },
            children: [new TextRun({ text: r.title, bold: true, size: 20, color: r.titleStyle?.color ? hex(r.titleStyle.color) : hex(brandTextColor(ctx.brandColor)), font: FONT })],
          }),
        );
      } else if (m.pageBreak && !first) {
        out.push(new Paragraph({ pageBreakBefore: true, children: [] }));
      }
      const rows = formLines(r.fields, m.perLine).map(
        (line) =>
          new TableRow({
            cantSplit: true,
            children: Array.from({ length: m.perLine }).flatMap((_, k) => {
              const f = line[k];
              return [
                cell(f?.label ?? '', widths[k * 2], { color: MUTED, size: 15, fill }),
                cell(f?.text ?? '', widths[k * 2 + 1], { bold: !!f?.style?.bold, color: f?.style?.color ? hex(f.style.color) : undefined, fill: f?.style?.fill ? hex(f.style.fill) : fill, size: 18 }),
              ];
            }),
          }),
      );
      if (rows.length) out.push(table(rows, widths));
      first = false;
    }
  });
  return { head, content: out };
}

function sheetChildren(ctx: ReportContext, m: SheetModel, generated: string, brand: string, usable: number, newPage: boolean): SheetBlocks {
  const head = sheetHead(ctx, { title: m.title, count: m.rowCount, filters: m.filters, noFiltersText: m.noFiltersText }, generated, hex(brandTextColor(ctx.brandColor)), usable, newPage);
  const out: Array<Paragraph | Table> = [];

  if (m.headers.length === 0) return { head, content: [new Paragraph({ text: 'This sheet has no columns.' })] };
  const theme = themeOf(ctx.theme);
  const widths = shareWidths(m, usable, 600);
  const fontSize = m.headers.length > 10 ? 13 : m.headers.length > 6 ? 15 : 17; // half-points
  const pad = Math.round(theme.padY * 12); // 6e: cell padding in twips (classic 30, as before)
  const lines = theme.rowLines;
  const headerRow = new TableRow({
    tableHeader: true, // repeats at the top of every page
    cantSplit: true,
    children: m.headers.map((text, i) =>
      // 6e: filled brand header, or brand text over a rule (minimal)
      theme.headerFill
        ? cell(text, widths[i], { align: m.numeric[i] ? 'right' : 'left', bold: true, color: hex(contrastText(ctx.brandColor)), fill: brand, size: fontSize, padY: pad })
        : cell(text, widths[i], { align: m.numeric[i] ? 'right' : 'left', bold: true, color: hex(brandTextColor(ctx.brandColor)), size: fontSize, bottomRule: brand, padY: pad }),
    ),
  });
  const rowsOf = (rows: ModelCell[][]) => rows.map((r, ri) => modelRow(r, widths, fontSize, theme.zebra && ri % 2 === 1 ? ZEBRA : undefined, undefined, pad));
  const totalFill = theme.headerFill ? tintHex(ctx.brandColor, 0.93) : undefined;

  if (!m.groups.some((g) => g.band)) {
    const rows = [headerRow, ...rowsOf(m.groups.flatMap((g) => g.rows))];
    if (m.grand) rows.push(modelRow(m.grand, widths, fontSize, totalFill, brand, pad));
    if (rows.length === 1) rows.push(new TableRow({ children: [cell('No data for the current filters', usable, { span: m.headers.length, color: MUTED, size: fontSize })] }));
    return { head, content: [table(rows, widths, lines)] };
  }

  // grouped: a Heading 2 per group (Word's contents lists it), then that group's table.
  // The row count sits on its own line: the contents shows a heading's whole text, and the
  // PDF's contents lists just "Currency Code: CAD".
  m.groups.forEach((g, gi) => {
    const band = theme.bandFill ? ({ type: ShadingType.CLEAR, fill: tintHex(ctx.brandColor, 0.88), color: 'auto' } as const) : undefined;
    out.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        pageBreakBefore: m.pageBreakPerGroup && gi > 0,
        shading: band,
        spacing: { before: 160, after: 0 },
        children: [new TextRun({ text: `${g.band!.label}: `, color: MUTED, bold: false }), new TextRun({ text: g.band!.value })],
      }),
      new Paragraph({
        keepNext: true,
        shading: band,
        spacing: { after: 40 },
        children: [new TextRun({ text: `${g.band!.rows.toLocaleString(REPORT_LOCALE)} rows`, size: 15, color: MUTED, font: FONT })],
      }),
    );
    const rows = [headerRow, ...rowsOf(g.rows)];
    if (g.total) rows.push(modelRow(g.total, widths, fontSize, totalFill, brand, pad));
    out.push(table(rows, widths, lines));
  });
  if (m.grand) out.push(new Paragraph({ text: '' }), table([modelRow(m.grand, widths, fontSize, totalFill, brand, pad)], widths, lines));
  return { head, content: out };
}

/** A sheet's heading (title, filters, parameters) and what follows it (its table or cards). */
interface SheetBlocks {
  head: Array<Paragraph | Table>;
  content: Array<Paragraph | Table>;
}

// ---------- 5c-3: native charts ----------

const PX_PER_TWIP = 1 / 15; // 96 dpi
/** Above this many labelled points Word's value labels (which can't hide overlaps) are left out. */
const MAX_LABELLED_POINTS = 60;

/** The sheet with its chart above or below the table, or alone ("chart only"), as in the PDF. */
function withChart(sheet: SheetBlocks, chart: SheetChart | undefined, usable: number, images: ChartImages, failed: Set<ChartModel>): Array<Paragraph | Table> {
  if (!chart) return [...sheet.head, ...sheet.content];
  if (!chart.model && chart.table) {
    // "Tableau visual from the sheet": a text / highlight table as a real Word table
    const block = crossTableBlock(chart.table, usable);
    if (chart.placement === 'only') return [...sheet.head, ...block];
    if (chart.placement === 'below') return [...sheet.head, ...sheet.content, new Paragraph({ text: '' }), ...block];
    return [...sheet.head, ...block, new Paragraph({ text: '' }), ...sheet.content];
  }
  if (!chart.model && chart.picture?.png) {
    // "Tableau visual from the sheet": Tableau's drawing, as a picture
    const pic = chart.picture;
    const k = Math.min(1, (usable * PX_PER_TWIP) / pic.png!.width);
    const block = [
      new Paragraph({ keepNext: true, spacing: { before: 60, after: 0 }, children: [new TextRun({ text: pic.title, bold: true, size: 20, color: '1F2933', font: FONT })] }),
      new Paragraph({
        keepNext: pic.notes.length > 0,
        spacing: { before: 80, after: 80 },
        children: [shapeChartRun(pic, usable) ?? new ImageRun({ type: 'png', data: pic.png!.data, transformation: { width: Math.round(pic.png!.width * k), height: Math.round(pic.png!.height * k) }, altText: { name: pic.title, description: `Chart: ${pic.title}${pic.treemap ? ' ' + treemapMarker(pic.treemap.key!) : ''}`, title: pic.title } })],
      }),
      ...pic.notes.map((n) => note(n)),
    ];
    if (chart.placement === 'only') return [...sheet.head, ...block];
    if (chart.placement === 'below') return [...sheet.head, ...sheet.content, new Paragraph({ text: '' }), ...block];
    return [...sheet.head, ...block, ...sheet.content];
  }
  if (!chart.model) {
    // never lose the data: a chart that couldn't be built leaves the table in place
    return [...sheet.head, note(`Chart not drawn: ${chart.problem ?? 'it could not be built'}`), ...sheet.content];
  }
  const block = chartBlock(chart.model, usable, images.get(chart.model), failed);
  if (chart.placement === 'only') return [...sheet.head, ...block];
  if (chart.placement === 'below') return [...sheet.head, ...sheet.content, new Paragraph({ text: '' }), ...block];
  return [...sheet.head, ...block, ...sheet.content];
}

/** Title, caption, the chart (a native Word chart: Edit Data works) and the model's notes, kept together. */
function chartBlock(m: ChartModel, usable: number, png: ChartPng | undefined, failed: Set<ChartModel>): Array<Paragraph | Table> {
  // 5c-5 small multiples: labels count per panel
  const panels = m.panels ? panelModels(m) : undefined;
  const most = Math.max(...(panels ?? [m]).map((p) => p.categories.length * p.series.length));
  const labelled = m.labels && most <= MAX_LABELLED_POINTS;
  const points = most.toLocaleString(REPORT_LOCALE);
  const notes = [
    ...m.notes,
    ...(m.labels && !labelled && !png ? [`Value labels left out: ${points} points${panels ? ' per chart' : ''} are too many to label (Word can't hide the ones that overlap)`] : []),
    ...(png ? ['This chart is a picture: it could not be written as an editable Word chart'] : []),
  ];
  let body: Array<Paragraph | Table>;
  if (png) {
    // the native chart couldn't be written: the same chart as a picture, the page's width
    const k = Math.min(1, (usable * PX_PER_TWIP) / png.width);
    body = [
      new Paragraph({
        keepNext: notes.length > 0,
        spacing: { before: 80, after: 80 },
        children: [new ImageRun({ type: 'png', data: png.data, transformation: { width: Math.round(png.width * k), height: Math.round(png.height * k) }, altText: { name: m.title, description: `Chart: ${m.title}`, title: m.title } })],
      }),
    ];
  } else {
    try {
      body = panels ? panelTable(m, panels, usable, labelled, notes.length > 0) : [new Paragraph({ keepNext: notes.length > 0, spacing: { before: 80, after: 80 }, children: [new ChartRun(chartOptions(m, usable, labelled))] })];
    } catch (err) {
      // docx checks a chart against Office's rules; a refusal must not stop the whole export.
      // The chart is drawn again as a picture (this build is thrown away).
      failed.add(m);
      return [note(`The chart couldn't be drawn in Word: ${err instanceof Error ? err.message : String(err)}`)];
    }
  }
  return [
    new Paragraph({ keepNext: true, spacing: { before: 60, after: 0 }, children: [new TextRun({ text: m.title, bold: true, size: 20, color: '1F2933', font: FONT })] }),
    ...(m.caption ? [new Paragraph({ keepNext: true, children: [new TextRun({ text: m.caption, size: 15, color: MUTED, font: FONT })] })] : []),
    ...body,
    ...notes.map((n) => note(n)),
  ];
}

/**
 * 5c-5 small multiples: one legend line (Office can't share a legend between charts), then the
 * panels two per row in a borderless table, each a native chart titled with its value, on the
 * same scale unless "own scale".
 */
function panelTable(m: ChartModel, panels: ChartModel[], usable: number, labelled: boolean, keepWithNotes: boolean): Array<Paragraph | Table> {
  const out: Array<Paragraph | Table> = [];
  const names = new Map<string, string>();
  for (const s of m.series) if (!names.has(s.split ?? s.name)) names.set(s.split ?? s.name, s.color);
  if (m.legend && names.size > 1) {
    out.push(
      new Paragraph({
        keepNext: true,
        spacing: { before: 60, after: 40 },
        children: [...names].flatMap(([name, color], i) => [
          new TextRun({ text: '■ ', color: color.replace('#', '').toUpperCase(), size: 16, font: FONT }),
          new TextRun({ text: name + (i < names.size - 1 ? '     ' : ''), size: 16, color: '1F2933', font: FONT }),
        ]),
      }),
    );
  }
  const cols = panels.length === 1 ? 1 : 2;
  const cellWidth = Math.floor(usable / cols);
  const scales = m.panelOwnScale ? undefined : panelScales(m, 3);
  const none = { style: BorderStyle.NONE, size: 0, color: 'auto' };
  const rows: TableRow[] = [];
  for (let k = 0; k < panels.length; k += cols) {
    const cells = panels.slice(k, k + cols).map(
      (p) =>
        new TableCell({
          width: { size: cellWidth, type: WidthType.DXA },
          margins: { top: 40, bottom: 40, left: 0, right: 80 },
          children: [new Paragraph({ children: [new ChartRun(chartOptions(p, cellWidth - 80, labelled, { title: p.title, scales }))] })],
        }),
    );
    while (cells.length < cols) cells.push(new TableCell({ width: { size: cellWidth, type: WidthType.DXA }, children: [new Paragraph('')] }));
    rows.push(new TableRow({ cantSplit: true, children: cells }));
  }
  out.push(
    new Table({
      rows,
      columnWidths: Array(cols).fill(cellWidth),
      width: { size: cellWidth * cols, type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none },
    }),
  );
  if (keepWithNotes) out.push(new Paragraph({ spacing: { after: 0 }, children: [] }));
  return out;
}

/**
 * A Tableau text or highlight table as a Word table: the column field over its values, the row
 * fields down the side, Tableau's formatted numbers, highlight colours as cell shading. The
 * header rows repeat on every page.
 */
/** A text table in a placed block (`width` × `height` points): sized to fit it, as in the PDF and PowerPoint. */
function placedCrossDocx(t: CrossTable, width: number, height: number): Array<Paragraph | Table> {
  const f = fitCrossTable(t, width, height);
  const size = Math.max(10, Math.round(f.fontSize * 2)); // half-points
  const tw = f.widths.map((w) => Math.floor(w * 20));
  const padY = Math.round(f.padY * 20);
  const rows: TableRow[] = [];
  if (f.colField) {
    rows.push(new TableRow({ children: [...tw.slice(0, f.keyCols).map((w) => cell('', w, { size, padY })), cell(f.colField, tw.slice(f.keyCols).reduce((a, b) => a + b, 0), { align: 'center', bold: true, size, padY, color: '1F2933', span: tw.length - f.keyCols })] }));
  }
  rows.push(new TableRow({ children: f.heads.map((h, j) => cell(h, tw[j], { align: j >= f.keyCols ? 'right' : 'left', bold: true, size, padY, color: '1F2933', bottomRule: 'CBD2D9' })) }));
  for (const r of f.rows) {
    rows.push(new TableRow({ cantSplit: true, children: r.map((c, j) => cell(c.text, tw[j], { align: c.right ? 'right' : 'left', size, padY, color: hex(c.ink ?? '#1F2933'), fill: c.fill ? hex(c.fill) : undefined })) }));
  }
  const none = { style: BorderStyle.NONE, size: 0, color: 'auto' };
  return [
    new Table({
      rows,
      columnWidths: tw,
      width: { size: tw.reduce((a, b) => a + b, 0), type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      borders: { top: none, left: none, right: none, insideVertical: none, bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE }, insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: LINE } },
    }),
    ...(f.more ? [note(`+${f.more.toLocaleString('en-US')} more row${f.more === 1 ? '' : 's'}`)] : []),
    ...(f.note ? [note(f.note)] : []),
  ];
}

function crossTableBlock(t: CrossTable, usable: number): Array<Paragraph | Table> {
  const nRow = Math.max(1, t.rowFields.length);
  const nCol = t.colKeys.length;
  const size = nCol > 10 ? 15 : 18; // half-points
  const longest = (xs: string[]) => Math.max(4, ...xs.map((x) => x.length));
  const rowW = [...Array(nRow).keys()].map((k) => longest([t.rowFields[k] ?? '', ...t.rows.map((r) => r.keys[k] ?? '')]) * size * 6 + 200);
  const valW = longest([...t.colKeys, ...t.rows.flatMap((r) => r.cells.map((c) => c?.text ?? ''))]) * size * 6 + 240;
  const k = Math.min(1, usable / (rowW.reduce((a, b) => a + b, 0) + valW * nCol));
  const widths = [...rowW.map((w) => Math.floor(w * k)), ...Array(nCol).fill(Math.floor(valW * k))];
  const head = (text: string, w: number, align: 'left' | 'right', o: Partial<CellOpts> = {}) => cell(text, w, { align, size, color: '1F2933', bottomRule: 'CBD2D9', ...o });
  const rows: TableRow[] = [];
  if (t.colField) {
    rows.push(
      new TableRow({
        tableHeader: true,
        children: [...[...Array(nRow).keys()].map((i) => cell('', widths[i], { size })), cell(t.colField, widths.slice(nRow).reduce((a, b) => a + b, 0), { align: 'center', size, color: '1F2933', span: nCol })],
      }),
    );
  }
  rows.push(new TableRow({ tableHeader: true, children: [...[...Array(nRow).keys()].map((i) => head(t.rowFields[i] ?? '', widths[i], 'left')), ...t.colKeys.map((c, j) => head(c, widths[nRow + j], 'right'))] }));
  t.rows.forEach((r, ri) => {
    const zebra = !t.highlight && ri % 2 === 1 ? ZEBRA : undefined;
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          ...[...Array(nRow).keys()].map((i) => cell(r.keys[i] ?? '', widths[i], { size, color: '1F2933', fill: zebra })),
          ...r.cells.map((c, j) => cell(c?.text ?? '', widths[nRow + j], { size, align: isNumericCell(c) ? 'right' : 'left', color: hex(c?.ink ?? '#1F2933'), fill: c?.fill ? hex(c.fill) : zebra })),
        ],
      }),
    );
  });
  return [
    new Paragraph({ keepNext: true, spacing: { before: 60, after: 60 }, children: [new TextRun({ text: t.title, bold: true, size: 20, color: '1F2933', font: FONT })] }),
    new Table({
      rows,
      columnWidths: widths,
      width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
      layout: TableLayoutType.FIXED,
      // light rules between rows only, as in PowerPoint and the PDF (not Word's default grid)
      borders: {
        top: { style: BorderStyle.NONE, size: 0, color: 'auto' },
        left: { style: BorderStyle.NONE, size: 0, color: 'auto' },
        right: { style: BorderStyle.NONE, size: 0, color: 'auto' },
        insideVertical: { style: BorderStyle.NONE, size: 0, color: 'auto' },
        bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE },
        insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: LINE },
      },
    }),
    ...t.notes.map((n) => note(n)),
  ];
}

function note(text: string): Paragraph {
  return new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text, italics: true, size: 15, color: MUTED, font: FONT })] });
}

/**
 * The ChartModel as docx's ChartRun options. A chart with columns is a column (or bar) chart,
 * so the column width can be set; lines and areas join it as Word's "Combo". Office draws a
 * horizontal bar chart's first category at the bottom, so those come in reverse. Dates on a
 * time axis go in as Dates: Word then spaces them by date.
 */
function chartOptions(m: ChartModel, usable: number, labelled: boolean, panel?: { title: string; scales?: Array<{ min: number; max: number; step: number }> }): ChartRunOptions {
  const width = Math.round(usable * PX_PER_TWIP);
  const height = Math.round((m.height * 96) / 72);
  const order = m.horizontal ? [...m.categoryLabels.keys()].reverse() : [...m.categoryLabels.keys()];
  const time = m.xType === 'time';
  const categories = order.map((i) => (time ? new Date(m.categories[i] as number) : m.categoryLabels[i]));
  const withYear = time && new Date(m.categories[0] as number).getUTCFullYear() !== new Date(m.categories[m.categories.length - 1] as number).getUTCFullYear();
  const kinds = new Set(m.series.map((s) => s.kind));
  const type: 'column' | 'bar' | 'line' | 'area' = m.horizontal ? 'bar' : kinds.has('column') ? 'column' : kinds.has('line') ? 'line' : 'area';
  const many = m.categories.length;
  const columns = m.series.filter((s) => s.kind === 'column').length;
  const maxAbs = (axis: number) => axisMaxAbs(m, axis);
  const font = { name: FONT, size: panel ? 7 : 8, color: MUTED };
  const valueAxis = (i: number) => ({
    // panels (5c-5): no axis titles (the caption names the axes), the shared scale
    ...(panel ? {} : { title: { text: m.axes[i].title, font } }),
    ...(panel?.scales ? { minimum: panel.scales[i].min, maximum: panel.scales[i].max, interval: panel.scales[i].step } : {}),
    numberFormat: officeNumberFormat(m.axes[i].style, panel?.scales ? scaleTop(panel.scales[i]) : maxAbs(i), m.negatives),
    font,
    gridlines: i === 0,
  });
  // columns about as wide as the PDF's: ≈ 0.45 in alone, 0.25 in side by side (gap = % of one column)
  const plotIn = width / 96 - 1.6;
  const slot = (m.horizontal ? height / 96 - 0.6 : plotIn) / Math.max(1, many);
  const per = m.stacked ? 1 : m.horizontal ? Math.max(1, m.series.length) : Math.max(1, columns);
  const gapWidth = Math.round(Math.min(500, Math.max(30, (slot / (per > 1 ? 0.25 : 0.45) - per) * 100)));
  const names = new Set(m.series.map((s) => s.name));
  return {
    type,
    categories,
    series: m.series.map((s) => ({
      name: s.name,
      values: order.map((i) => s.values[i]),
      color: s.color.replace('#', '').toUpperCase(),
      ...(!m.horizontal && s.kind !== type ? { type: s.kind } : {}),
      ...(s.axis === 1 && !m.horizontal ? { axis: 'secondary' as const } : {}),
      ...(s.kind === 'line' ? { line: { width: 1.5 }, markers: many <= 40 ? { shape: 'circle' as const, size: 4 } : false } : {}),
      ...(labelled
        ? {
            dataLabels: {
              value: true,
              numberFormat: officeLabelFormat(s.style, s.values, m.negatives),
              font: { name: FONT, size: 7, color: '1F2933' },
              // Office allows a label position on columns and lines, not on areas (G36)
              ...(s.kind === 'column' ? { position: m.stacked ? ('center' as const) : ('outsideEnd' as const) } : s.kind === 'line' ? { position: 'above' as const } : {}),
            },
          }
        : {}),
    })),
    ...(type === 'column' || type === 'bar' ? { gapWidth, ...(m.stacked ? { stacking: 'stacked' as const, overlap: 100 } : {}) } : {}),
    categoryAxis: { font, gridlines: false, ...(time ? { numberFormat: withYear ? 'dd-mmm-yy' : 'dd-mmm' } : {}) },
    valueAxis: valueAxis(0),
    ...(m.axes.length > 1 ? { secondaryValueAxis: valueAxis(1) } : {}),
    legend: !panel && m.legend && names.size > 1 ? { position: names.size > 6 ? 'right' : 'top', font: { name: FONT, size: 8, color: '1F2933' } } : false,
    ...(panel ? { title: { text: panel.title, font: { name: FONT, size: 9, color: '1F2933' } } } : {}),
    emptyValues: 'gap',
    font: { name: FONT },
    transformation: { width, height },
    altText: { name: m.title, description: `Chart: ${m.title}` },
  } as ChartRunOptions;
}

/**
 * "Tableau visual from the sheet": a pie or a scatter plot as Word's own chart, the size of
 * Tableau's picture; undefined for any other visual (it goes in as the picture).
 */
function shapeChartRun(pic: ChartPicture, usable: number): ChartRun | undefined {
  if (!pic.pie && !pic.scatter) return undefined;
  const width = Math.round(usable * PX_PER_TWIP);
  const height = Math.round(width * Math.min(0.6, pic.png ? pic.png.height / pic.png.width : 0.45));
  const font = { name: FONT, size: 8, color: MUTED };
  const base = { transformation: { width, height }, altText: { name: pic.title, description: `Chart: ${pic.title}` }, font: { name: FONT } };
  try {
    if (pic.pie) {
      const p = pic.pie;
      return new ChartRun({
        ...base,
        type: 'pie',
        categories: p.slices.map((s) => s.label),
        series: [{ name: p.measure, values: p.slices.map((s) => s.value), colors: p.slices.map((s) => s.color.replace('#', '').toUpperCase()) }],
        dataLabels: { percentage: true, value: false, font: { name: FONT, size: 8, color: 'FFFFFF' } },
        legend: { position: 'right', font: { name: FONT, size: 8, color: '1F2933' } },
      } as ChartRunOptions);
    }
    const s = pic.scatter!;
    return new ChartRun({
      ...base,
      type: 'scatter',
      series: s.groups.map((g) => ({ name: g.name, points: g.points, color: g.color.replace('#', '').toUpperCase() })),
      markers: { shape: 'circle', size: 6 },
      lines: 'none',
      xAxis: { title: { text: s.xTitle, font }, numberFormat: s.xFormat, font, gridlines: false, crossesAt: 'minimum' }, // at the bottom, as in Tableau
      yAxis: { title: { text: s.yTitle, font }, numberFormat: s.yFormat, font, gridlines: true },
      legend: s.groups.length > 1 ? { position: 'right', font: { name: FONT, size: 8, color: '1F2933' } } : false,
    } as ChartRunOptions);
  } catch (err) {
    console.warn(`[PixelPrint] Word chart "${pic.title}": ${err instanceof Error ? err.message : String(err)}`);
    return undefined;
  }
}

/** 6e: lines between rows per theme: all (classic), light (modern), none (minimal). */
function table(rows: TableRow[], widths: number[], lines: 'all' | 'light' | 'none' = 'all'): Table {
  const between =
    lines === 'none'
      ? { style: BorderStyle.NONE, size: 0, color: 'auto' }
      : { style: BorderStyle.SINGLE, size: 2, color: lines === 'light' ? 'E9EDF1' : LINE };
  return new Table({
    rows,
    columnWidths: widths,
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    layout: TableLayoutType.FIXED,
    borders: {
      top: { style: BorderStyle.NONE, size: 0, color: 'auto' },
      bottom: { style: BorderStyle.SINGLE, size: 2, color: LINE },
      left: { style: BorderStyle.NONE, size: 0, color: 'auto' },
      right: { style: BorderStyle.NONE, size: 0, color: 'auto' },
      insideHorizontal: between,
      insideVertical: { style: BorderStyle.NONE, size: 0, color: 'auto' },
    },
  });
}

/** A data or total row; `topRule` = brand-coloured line above a total row. */
function modelRow(cells: ModelCell[], widths: number[], size: number, rowFill?: string, topRule?: string, padY?: number): TableRow {
  return new TableRow({
    cantSplit: true,
    children: cells.map((c, i) =>
      cell(c.text, widths[i], {
        align: c.align,
        bold: !!c.style?.bold,
        color: c.style?.color ? hex(c.style.color) : undefined,
        fill: c.style?.fill ? hex(c.style.fill) : rowFill,
        size,
        topRule,
        padY,
        doubleUnderline: c.doubleUnderline, // 6f accounting totals
      }),
    ),
  });
}

interface CellOpts {
  align?: 'left' | 'right' | 'center';
  bold?: boolean;
  color?: string;
  fill?: string;
  size?: number;
  span?: number;
  topRule?: string;
  bottomRule?: string; // 6e minimal header
  padY?: number; // 6e: top/bottom cell margin in twips (default 30)
  doubleUnderline?: boolean; // 6f: accounting double underline under the text
  font?: string; // a builder table's own font (Table style); default FONT
  // the paragraph mark (end-of-cell marker) takes the text's font and size too: Word makes a line
  // as tall as its mark, which is the document's 9 pt otherwise, so small text would get rows
  // taller than the PDF's and the page splits would drift
  mark?: boolean;
  middle?: boolean; // text centred in the cell's height (a row of a fixed height)
}

function cell(text: string, width: number, o: CellOpts): TableCell {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    columnSpan: o.span,
    ...(o.middle ? { verticalAlign: VerticalAlignTable.CENTER } : {}),
    shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill, color: 'auto' } : undefined,
    borders: o.topRule
      ? { top: { style: BorderStyle.SINGLE, size: 8, color: o.topRule } }
      : o.bottomRule
        ? { bottom: { style: BorderStyle.SINGLE, size: 12, color: o.bottomRule } }
        : undefined,
    margins: { top: o.padY ?? 30, bottom: o.padY ?? 30, left: 70, right: 70 },
    children: [
      new Paragraph({
        alignment: o.align === 'right' ? AlignmentType.RIGHT : o.align === 'center' ? AlignmentType.CENTER : AlignmentType.LEFT,
        ...(o.mark ? { run: { size: o.size, font: o.font ?? FONT } } : {}),
        children: [
          new TextRun({ text, bold: o.bold, color: o.color, size: o.size, font: o.font ?? FONT, ...(o.doubleUnderline ? { underline: { type: UnderlineType.DOUBLE } } : {}) }),
        ],
      }),
    ],
  });
}

function blockHeading(text: string, brand: string): Paragraph {
  return new Paragraph({ spacing: { before: 160, after: 40 }, children: [new TextRun({ text, bold: true, color: brand, size: 18, font: FONT })] });
}

function heading(text: string, brand: string, size: number, pageBreakBefore: boolean): Paragraph {
  return new Paragraph({ pageBreakBefore, spacing: { after: 120 }, children: [new TextRun({ text, bold: true, size, color: brand, font: FONT })] });
}

function keyValueTable(rows: Array<[string, string, boolean]>, usable: number): Table {
  const widths = [Math.round(usable * 0.28), usable - Math.round(usable * 0.28)];
  return table(
    rows.map(
      ([k, v, muted]) =>
        new TableRow({ children: [cell(k, widths[0], { color: MUTED, size: 16 }), cell(v, widths[1], { color: muted ? MUTED : undefined, size: 16 })] }),
    ),
    widths,
  );
}

interface Logo {
  type: 'png' | 'jpg';
  data: Uint8Array;
  small: { width: number; height: number };
  large: { width: number; height: number };
}

function logoImage(dataUrl: string): Logo {
  const l = decodeLogo(dataUrl);
  return { type: l.type, data: l.data, small: fitLogo(l, 110, 22), large: fitLogo(l, 320, 110) };
}

function hex(color: string): string {
  return color.replace('#', '').toUpperCase();
}

function tintHex(color: string, amount: number): string {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color);
  if (!m) return ZEBRA;
  return m.slice(1).map((x) => Math.round(parseInt(x, 16) + (255 - parseInt(x, 16)) * amount).toString(16).padStart(2, '0')).join('').toUpperCase();
}
