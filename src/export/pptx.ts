import JSZip from 'jszip';
import PptxGenJS from 'pptxgenjs';
import { fingerprint, formatGenerated, REPORT_LOCALE, type ReportContext } from '../report/context';
import { decodeLogo, fitLogo } from '../report/logo';
import { buildFormModel, buildSheetModel, formLines, shareWidths, type FormModel, type ModelCell, type SheetModel } from '../report/model';
import { brandTextColor, contrastText } from '../report/template';
import { themeOf } from '../report/theme';
import { DEFAULT_TABLE_SIZE, TABLE_FONTS, tableLook } from '../report/tableStyle';
import type { SheetData } from '../tableau/sheets';
import { FRAME, fitCrossTable, fitHeader, fitHeading, fitText, HEAD_PT, placedCharts, placedContents, type Box, type PlacedItem, type PlacedPlan } from './placed';
import { gridWidths } from './placedTable';
import { styleNumbers } from '../report/model';
import { cleanColumnName } from '../report/columns';
import { cellStyle, rowStyle } from '../report/conditional';
import { axisMaxAbs, officeLabelFormat, officeNumberFormat, panelModels, panelScales, scaleTop, type ChartModel } from '../charts/model';
import { fitInBox, preparePictures, withChartImageFallback, type ChartImages } from './chartImage';
import type { ChartPicture } from '../charts/model';
import { isNumericCell, type CrossTable } from '../charts/crossTable';
import { placeTreemapsPptx, treemapMarker, treemapsOf } from './officeTreemap';
import type { PieData, ScatterData } from '../charts/shapes';

// Phase 5e: the report as PowerPoint slides (widescreen 13.33 × 7.5 in). Same content as the
// PDF: optional cover slide, contents slide (slide numbers, clickable), and per sheet its
// filters and the table split over as many slides as needed, the header row repeated on
// each. Groups, totals and rule colours as in the PDF. Watermark, logo, footer and slide
// number on every slide (slide master).
//
// We paginate ourselves (row heights estimated from text length and column width) instead
// of pptxgenjs' autoPage, so we know on which slide each sheet and group starts.

export const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

// the slide's size: wide (13.33 × 7.5 in) for the classic export; the report's page (A4, Letter or
// Legal, portrait or landscape) for a report made in the builder
let W = 13.333;
let H = 7.5;
const SIDE = 0.45;
const BODY_TOP = 0.7;
let BODY_BOTTOM = 6.95;
const WIDE = { w: 13.333, h: 7.5 };

/** Slides of this size (inches) for the next deck. */
function slideSize(size: { w: number; h: number }): void {
  W = size.w;
  H = size.h;
  BODY_BOTTOM = H - 0.55;
}
const FONT = 'Calibri';
const MUTED = '7B8794';
const LINE = 'D9E2EC';
const ZEBRA = 'F5F7FA';
const MASTER = 'PIXELPRINT';
const CONTENTS_PER_SLIDE = 16;

type Row = { kind: 'header' | 'band' | 'data' | 'total'; cells: PptxGenJS.TableCell[]; height: number };
interface SheetSlide {
  model: SheetModel;
  first: boolean; // first slide of the sheet (title, filters)
  rows: Row[];
}
interface ContentsEntry {
  text: string;
  slide: number;
  indent: boolean;
}

/**
 * Charts are native PowerPoint charts (editable: right-click → Edit Data). One that PowerPoint's
 * library can't write goes in as a picture of the same chart instead (src/export/chartImage.ts).
 */
export async function buildPptx(ctx: ReportContext, sheets: SheetData[]): Promise<Blob> {
  await preparePictures(sheets); // "Tableau visual from the sheet" pictures
  treemapsOf(sheets); // numbers the treemaps for their placeholder pictures
  const models = sheets.flatMap((s) => (s.chart?.model ? [s.chart.model] : []));
  // the chart slide's body: 12.4 in wide, about 4.6 in tall under the heading → px at 96 dpi
  return withChartImageFallback(models, () => ({ width: Math.round((W - 2 * SIDE) * 96), plotHeight: 400 }), (images, failed) => buildPptxOnce(ctx, sheets, images, failed));
}

async function buildPptxOnce(ctx: ReportContext, sheets: SheetData[], images: ChartImages, failed: Set<ChartModel>): Promise<Blob> {
  const { pptx, brand, ink, logo, logoData, generated, watermarkOptions } = newDeck(ctx, sheets);

  // 1. lay out every sheet's slides (5f: a sheet is a table or a form). 5c-2: a chart is a
  //    slide of its own: the sheet's first slide (heading + filters + chart) when it goes above
  //    the table or alone, a "continued" slide after the table when it goes below.
  type SheetPlan = { title: string; head: HeadInfo & { title: string; count: number }; chart?: { model?: ChartModel; picture?: ChartPicture; table?: CrossTable; placement: 'above' | 'below' | 'only' }; form?: FormPlan; table?: Plan };
  const plans: SheetPlan[] = sheets.map((sd) => {
    const chart = sd.chart?.model || sd.chart?.picture?.png || sd.chart?.table ? { model: sd.chart.model, picture: sd.chart.picture, table: sd.chart.table, placement: sd.chart.placement } : undefined;
    const tableToo = chart?.placement !== 'only';
    const continued = chart?.placement === 'above' || chart?.placement === 'only'; // the chart slide carries the heading
    if (sd.layout?.form) {
      const fm = buildFormModel(sd, ctx);
      return { title: fm.title, head: { title: fm.title, count: fm.recordCount, filters: fm.filters, noFiltersText: fm.noFiltersText }, chart, form: tableToo ? paginateForm(fm, ctx, continued) : undefined };
    }
    const m = buildSheetModel(sd, ctx);
    return { title: m.title, head: { title: m.title, count: m.rowCount, filters: m.filters, noFiltersText: m.noFiltersText }, chart, table: tableToo ? paginate(m, ctx, continued) : undefined };
  });
  const chartFirst = (p: SheetPlan) => !!p.chart && p.chart.placement !== 'below';
  // a chart is one slide; a Tableau text/highlight table as many as its rows need
  const chartSlides = (p: SheetPlan) => (!p.chart ? 0 : p.chart.table ? crossPages(p.chart.table).length : 1);
  const slideCount = (p: SheetPlan) => (p.form?.slides.length ?? p.table?.slides.length ?? 0) + chartSlides(p);
  const starts = (p: SheetPlan) => (p.form?.groupStarts ?? p.table?.groupStarts ?? []).map((g) => ({ ...g, slideIndex: g.slideIndex + (chartFirst(p) ? chartSlides(p) : 0) }));

  // 2. number them: cover, contents, then sheets → contents entries with slide numbers
  const contentsEntriesCount = plans.reduce((n, p) => n + 1 + (ctx.contentsGroups ?? true ? starts(p).length : 0), 0);
  const contentsSlides = ctx.contents ? Math.max(1, Math.ceil(contentsEntriesCount / CONTENTS_PER_SLIDE)) : 0;
  let next = 1 + (ctx.coverPage ? 1 : 0) + contentsSlides;
  const entries: ContentsEntry[] = [];
  plans.forEach((p) => {
    entries.push({ text: p.title, slide: next, indent: false });
    if (ctx.contentsGroups ?? true) for (const gs of starts(p)) entries.push({ text: gs.text, slide: next + gs.slideIndex, indent: true });
    next += slideCount(p);
  });

  // 3. draw
  if (ctx.coverPage) coverSlide(pptx, ctx, generated, logoData, logo, brand, ctx.watermark ? () => [ctx.watermark!, watermarkOptions] as const : undefined);
  for (let c = 0; c < contentsSlides; c++) contentsSlide(pptx, entries.slice(c * CONTENTS_PER_SLIDE, (c + 1) * CONTENTS_PER_SLIDE), ink, c > 0);
  plans.forEach((p) => {
    if (p.chart?.table && chartFirst(p)) crossTableSlides(pptx, ctx, p.head, p.chart.table, true, generated);
    else if (p.chart && chartFirst(p)) chartSlide(pptx, ctx, p.head, p.chart, true, generated, images, failed);
    if (p.form) p.form.slides.forEach((s) => formSlide(pptx, ctx, p.form!, s, generated));
    else p.table?.slides.forEach((s) => sheetSlide(pptx, ctx, s, generated, p.table!.colW, p.table!.fontSize, brand));
    if (p.chart?.table && !chartFirst(p)) crossTableSlides(pptx, ctx, p.head, p.chart.table, false, generated);
    else if (p.chart && !chartFirst(p)) chartSlide(pptx, ctx, p.head, p.chart, false, generated, images, failed);
  });

  return finishDeck(pptx, sheets);
}

/** A new deck: wide slides, the PixelPrint slide master (logo, title, footer, slide number, watermark). */
function newDeck(ctx: ReportContext, sheets: SheetData[]) {
  const pptx = new PptxGenJS();
  if (W === WIDE.w && H === WIDE.h) pptx.layout = 'LAYOUT_WIDE';
  else {
    pptx.defineLayout({ name: 'PIXELPRINT_PAGE', width: W, height: H });
    pptx.layout = 'PIXELPRINT_PAGE';
  }
  pptx.title = ctx.title;
  pptx.subject = fingerprint(ctx, sheets.map((s) => ({ sheet: s.sheet, rows: s.rows.length })));
  pptx.author = 'PixelPrint';
  pptx.company = 'PixelPrint';

  const brand = hex(ctx.brandColor); // fills, rules, watermark
  const ink = hex(brandTextColor(ctx.brandColor)); // brand-coloured text, readable for light colours
  const logo = decodeLogo(ctx.logo);
  const logoData = `image/${logo.type === 'jpg' ? 'jpeg' : 'png'};base64,${logo.base64}`;
  const small = fitLogo(logo, 1.4, 0.3);
  const generated = formatGenerated(ctx);
  // faint diagonal text, like the PDF's; on the master (every slide) and on the cover
  const watermarkOptions: PptxGenJS.TextPropsOptions = { x: 0.6, y: H / 2 - 1.2, w: W - 1.2, h: 2.4, fontSize: Math.round(110 * Math.min(1, W / 13.333)), bold: true, color: brand, transparency: 90, rotate: -24, align: 'center', valign: 'middle', fontFace: FONT };
  const watermark = ctx.watermark ? [{ text: { text: ctx.watermark, options: watermarkOptions } }] : [];

  pptx.defineSlideMaster({
    title: MASTER,
    background: { color: 'FFFFFF' },
    objects: [
      ...watermark,
      { rect: { x: 0, y: 0, w: W, h: 0.06, fill: { color: brand } } },
      { image: { x: SIDE, y: 0.16, w: small.width, h: small.height, data: logoData } },
      { text: { text: ctx.title, options: { x: SIDE + small.width + 0.1, y: 0.12, w: Math.min(8, W - 2 * SIDE - small.width - 0.1), h: 0.38, fontSize: 11, bold: true, color: ink, fontFace: FONT, valign: 'middle' } } },
      {
        text: {
          text: [ctx.footerText.trim(), `Generated ${generated}`, 'PixelPrint'].filter(Boolean).join(' · '),
          options: { x: SIDE, y: H - 0.42, w: W - 2 * SIDE - 1, h: 0.3, fontSize: 8, color: MUTED, fontFace: FONT },
        },
      },
    ],
    slideNumber: { x: W - SIDE - 0.8, y: H - 0.42, w: 0.8, h: 0.3, fontSize: 9, color: MUTED, fontFace: FONT, align: 'right' },
  });
  return { pptx, brand, ink, logo, logoData, generated, watermarkOptions };
}

// pptxgenjs 4.0.1 fills a JSZip (the same jszip module as ours) and ends `write()` with
// `zip.generateAsync({ type: outputType })`. Asked for this private type, generateAsync hands
// back that JSZip itself, so the deck's files can be compressed directly instead of being
// written as an uncompressed zip (117 MB for a 417-slide table) and read back. Every other
// generateAsync call (Word, Excel, the treemap workbooks, pptxgenjs's own embedded workbooks)
// goes through unchanged.
const DECK_ZIP = 'pixelprint-deck-zip';
let deckZipHook = false;

/** pptxgenjs's own JSZip with every deck file added and nothing written yet. */
async function deckZip(pptx: PptxGenJS): Promise<JSZip> {
  if (!deckZipHook) {
    deckZipHook = true;
    const proto = JSZip.prototype as unknown as { generateAsync: (this: JSZip, ...args: unknown[]) => Promise<unknown> };
    const generate = proto.generateAsync;
    proto.generateAsync = function (this: JSZip, ...args: unknown[]) {
      return (args[0] as { type?: unknown } | undefined)?.type === DECK_ZIP ? Promise.resolve(this) : generate.apply(this, args);
    };
  }
  try {
    const zip = (await pptx.write({ outputType: DECK_ZIP as never })) as unknown;
    if (zip instanceof JSZip) return zip;
  } catch {
    // fall through to the plain write below
  }
  // A pptxgenjs that doesn't pass outputType through: write it uncompressed and read it back,
  // as before. Writing twice is safe (placeholders and media are only added once).
  return JSZip.loadAsync((await pptx.write({ outputType: 'arraybuffer' })) as ArrayBuffer);
}

/** Write the deck: editable treemaps, combo and scatter fixes, compressed. */
async function finishDeck(pptx: PptxGenJS, sheets: SheetData[]): Promise<Blob> {
  // Compress. pptxgenjs stores the zip uncompressed (16 MB for 56 slides of tables) and in
  // 4.0.1 `write()` can't compress: with an outputType it ignores `compression`, without one
  // it crashes. So take the JSZip it filled (JSZip is what pptxgenjs is built on) and
  // compress that with DEFLATE.
  const zip = await deckZip(pptx);
  // treemaps: Tableau's picture becomes the fallback of an editable Office treemap
  await placeTreemapsPptx(zip, treemapsOf(sheets));
  // 5c-2: pptxgenjs puts the categories ON the tick marks (crossBetween midCat) in every combo
  // that has an area, which cuts the first and last column in half. Columns need them BETWEEN
  // the tick marks (Excel's own area + column combos do the same); an area then starts and ends
  // half a slot in, like the PDF's (G37)
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))) {
    const xml = await zip.file(name)!.async('string');
    if (xml.includes('<c:barChart>') && xml.includes('<c:crossBetween val="midCat"/>')) zip.file(name, xml.replace(/<c:crossBetween val="midCat"\/>/g, '<c:crossBetween val="between"/>'));
    // scatter plots: pptxgenjs shares one x column between the series, so each series has blank
    // cells for the other series' points: leave those points out of its values (a sparse cache,
    // as Office writes it). And the x labels go at the bottom (pptxgenjs ignores catAxisLabelPos
    // on a scatter's x axis, which is a value axis)
    if (xml.includes('<c:scatterChart>')) {
      const fixed = xml
        .replace(/<c:pt idx="\d+"><c:v><\/c:v><\/c:pt>/g, '')
        .replace(/(<c:valAx>(?:(?!<\/c:valAx>)[\s\S])*?<c:axPos val="b"\/>(?:(?!<\/c:valAx>)[\s\S])*?<c:tickLblPos val=")nextTo"/, '$1low"');
      zip.file(name, fixed);
    }
  }
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 }, mimeType: PPTX_MIME });
  return new Blob([bytes as Uint8Array<ArrayBuffer>], { type: PPTX_MIME });
}

// ---------- the report builder's pages: one slide each, every visual at its place ----------

/**
 * The builder's layout as slides the size of its page (A4, Letter or Legal, portrait or landscape):
 * a page's usable area fills the slide's body, and every visual goes at its box: native charts (editable), Tableau's
 * pictures, tables with the rows that fit (the rest on the continuation slides the plan added).
 */
export async function buildPptxPlaced(ctx: ReportContext, plan: PlacedPlan): Promise<Blob> {
  // slides the size and orientation of the report's page, so each page is laid out as drawn
  slideSize({ w: plan.geometry.width / 72, h: plan.geometry.height / 72 });
  try {
    return await buildPptxPlacedSized(ctx, plan);
  } finally {
    slideSize(WIDE);
  }
}

async function buildPptxPlacedSized(ctx: ReportContext, plan: PlacedPlan): Promise<Blob> {
  const sheets = plan.pages.flatMap((p) => p.items.map((i) => i.data));
  await preparePictures(sheets);
  treemapsOf(sheets);
  const fit = slideFit(plan);
  const charts = placedCharts(plan);
  const sizes = new Map(
    charts.map(({ model, item }) => {
      const b = fit(item.box);
      return [model, { width: Math.round(b.w * 96), plotHeight: Math.max(120, Math.round((b.h - fit.head) * 96) - 70) }] as const;
    }),
  );
  return withChartImageFallback(
    charts.map((c) => c.model),
    (m) => sizes.get(m) ?? { width: 960, plotHeight: 400 },
    (images, failed) => buildPptxPlacedOnce(ctx, plan, sheets, images, failed),
  );
}

/** Points on the report page → inches on the slide (the page's usable area fitted into the slide body). */
function slideFit(plan: PlacedPlan) {
  const g = plan.geometry.usable;
  const bodyW = W - 2 * SIDE;
  const bodyH = BODY_BOTTOM - BODY_TOP;
  const scale = Math.min(bodyW / (g.width / 72), bodyH / (g.height / 72));
  const ox = SIDE + (bodyW - (g.width / 72) * scale) / 2;
  const oy = BODY_TOP + (bodyH - (g.height / 72) * scale) / 2;
  const toSlide = (b: Box) => ({ x: ox + ((b.x - g.x) / 72) * scale, y: oy + ((b.y - g.y) / 72) * scale, w: (b.width / 72) * scale, h: (b.height / 72) * scale });
  return Object.assign(toSlide, { scale, head: (HEAD_PT / 72) * scale });
}

async function buildPptxPlacedOnce(ctx: ReportContext, plan: PlacedPlan, sheets: SheetData[], images: ChartImages, failed: Set<ChartModel>): Promise<Blob> {
  // the watermark isn't on the slide master (it would sit under the tables and charts): it's
  // laid on top of each slide, last
  const { pptx, brand, ink, logo, logoData, generated, watermarkOptions } = newDeck({ ...ctx, watermark: '' }, sheets);
  const onTop = (slide: PptxGenJS.Slide, front = false) => {
    if (ctx.watermark && !(front && ctx.watermarkSkipFront)) slide.addText(ctx.watermark, { ...watermarkOptions, color: brand });
  };
  if (ctx.coverPage) coverSlide(pptx, ctx, generated, logoData, logo, brand, ctx.watermark && !ctx.watermarkSkipFront ? () => [ctx.watermark!, { ...watermarkOptions, color: brand }] as const : undefined);
  if (ctx.contents) {
    // every visual and its slide (the contents may take more than one slide)
    const groups = ctx.contentsGroups ?? true;
    const count = Math.max(1, Math.ceil(placedContents(plan, 0, groups).length / CONTENTS_PER_SLIDE));
    const entries = placedContents(plan, 1 + (ctx.coverPage ? 1 : 0) + count, groups).map((e) => ({ text: e.title, slide: e.page, indent: !!e.group }));
    for (let c = 0; c < count; c++) onTop(contentsSlide(pptx, entries.slice(c * CONTENTS_PER_SLIDE, (c + 1) * CONTENTS_PER_SLIDE), ink, c > 0), true);
  }
  const fit = slideFit(plan);
  for (const page of plan.pages) {
    const slide = pptx.addSlide({ masterName: MASTER });
    for (const item of page.items) {
      const box = fit(item.box);
      if (item.frame) {
        // "Borders around visuals": a light rounded rectangle, behind the visual
        const f = fit(item.frame);
        slide.addShape(pptx.ShapeType.roundRect, { x: f.x, y: f.y, w: f.w, h: f.h, rectRadius: (FRAME.radius / 72) * fit.scale, line: { color: FRAME.color.slice(1), width: FRAME.width }, fill: { color: 'FFFFFF', transparency: 100 } });
      }
      if (item.kind === 'text') {
        placedText(slide, item.text!, box, fit.scale);
        continue;
      }
      placedHeading(slide, item, box, fit.head, fit.scale, ink);
      const area = { x: box.x, y: box.y + fit.head, w: box.w, h: Math.max(0.3, box.h - fit.head) };
      if (item.kind === 'note') {
        slide.addText(item.note ?? '', { ...area, h: 0.3, fontSize: 9, italic: true, color: MUTED, fontFace: FONT, margin: 0, valign: 'top' });
      } else if (item.kind === 'table') {
        placedTableSlide(slide, ctx, item, area, fit.scale);
      } else {
        placedChart(pptx, slide, item, area, images, failed, fit.scale);
      }
    }
    onTop(slide);
  }
  return finishDeck(pptx, sheets);
}

/** A text box: its paragraphs (alignment, bullets) and formatted runs, at the box's size. */
function placedText(slide: PptxGenJS.Slide, t: NonNullable<PlacedItem['text']>, box: { x: number; y: number; w: number; h: number }, scale: number): void {
  const runs: PptxGenJS.TextProps[] = [];
  t.paragraphs.forEach((p, pi) => {
    const parts = p.runs.length ? p.runs : [{ text: '' }];
    parts.forEach((r, ri) => {
      const last = ri === parts.length - 1 && pi < t.paragraphs.length - 1;
      runs.push({
        text: r.text,
        options: {
          ...('bold' in r && r.bold ? { bold: true } : {}),
          ...('italic' in r && r.italic ? { italic: true } : {}),
          ...('underline' in r && r.underline ? { underline: { style: 'sng' as const } } : {}),
          ...('color' in r && r.color ? { color: hex(r.color) } : {}),
          align: p.align ?? 'left',
          ...(p.bullet ? { bullet: true } : {}),
          ...(last ? { breakLine: true } : {}),
        },
      });
    });
  });
  slide.addText(runs, { ...box, fontSize: Math.max(6, t.size * scale), fontFace: FONT, color: '1F2933', valign: 'top', margin: 2 });
}

function placedHeading(slide: PptxGenJS.Slide, item: PlacedItem, box: { x: number; y: number; w: number }, h: number, scale: number, ink: string): void {
  // cut to the block (less the row count) on one line: PowerPoint doesn't apply 'shrink' until the text is edited,
  // so a long heading on a narrow block (a KPI tile from a dashboard layout) would wrap over the visual below
  const size = Math.max(8, 9.5 * scale);
  const rowsRoom = item.kind === 'table' && item.rowsText ? item.rowsText.length * Math.max(7, 7.5 * scale) * 0.55 + 6 : 0;
  const title = fitHeading(item.title, !!item.continued, Math.max(1, box.w * 72 - rowsRoom), size);
  slide.addText(title, { x: box.x, y: box.y, w: box.w, h, fontSize: size, bold: true, color: ink, fontFace: FONT, margin: 0, valign: 'top', wrap: false });
  if (item.kind === 'table' && item.rowsText) {
    slide.addText(item.rowsText, {
      x: box.x,
      y: box.y,
      w: box.w,
      h,
      fontSize: Math.max(7, 7.5 * scale),
      color: MUTED,
      fontFace: FONT,
      margin: 0,
      align: 'right',
      valign: 'top',
    });
  }
}

/**
 * A placed table's lines on this slide: the column header (not for a Form), group bands, rows,
 * group and grand totals, or a Form's record headings and label/value pairs, in the report's
 * table style, number style, rules and colour scales, and the table's own look (Table style:
 * font, text size, colours, stripes). One line per row: it fits its box.
 *
 * PowerPoint's row heights are only minimums (a cell whose text wraps makes its row taller and
 * the table runs past its box), so every text is cut to one line of its column (a header to two)
 * and the rows are exactly the heights the plan split the table with (TableGrid.metrics).
 */
function placedTableSlide(slide: PptxGenJS.Slide, ctx: ReportContext, item: PlacedItem, area: { x: number; y: number; w: number; h: number }, scale: number): void {
  const grid = item.grid!;
  const lines = grid.lines.slice(item.lineFrom ?? 0, item.lineTo ?? grid.lines.length);
  const theme = themeOf(ctx.theme);
  const look = tableLook(grid.style, theme, ctx.brandColor);
  const m = grid.metrics;
  // the slide is the page fitted into the slide's body: every size scales with it
  const fontSize = m.fontSize * scale;
  const rowH = (m.rowPt / 72) * scale;
  // padding grows with the text: today's margins at 7.5 pt (inches: pptxgenjs reads values under 1 as inches)
  const k = m.fontSize / DEFAULT_TABLE_SIZE;
  const margin: [number, number, number, number] = [0.01 * k, 0.04 * k, 0.01 * k, 0.04 * k];
  const padX = 6 * k; // the left and right margins in points (2 × 2.88), with a little to spare
  const colW = gridWidths(grid, area.w * 72, m.minColPt).map((w) => w / 72);
  const cols = colW.length;
  const brandHex = hex(ctx.brandColor);
  const inkHex = hex(brandTextColor(ctx.brandColor));
  const bodyText = look.text ?? '#1F2933';
  const rowLine = { type: theme.rowLines === 'none' || grid.form ? ('none' as const) : ('solid' as const), pt: 0.5, color: theme.rowLines === 'light' ? 'ECEFF3' : LINE };
  const none = { type: 'none' as const };
  const rows: PptxGenJS.TableRow[] = [];
  const heights: number[] = [];
  if (grid.headers) {
    rows.push(
      grid.headers.map((text, i) => ({
        text: fitHeader(text, colW[i] * 72 - padX, fontSize, m.charEm),
        options: {
          bold: true,
          color: hex(look.headText),
          ...(look.headFill ? { fill: { color: hex(look.headFill) } } : {}),
          align: grid.numeric[i] ? 'right' : 'left',
          // no header fill: a brand-coloured rule under the header instead
          border: [none, none, { type: 'solid' as const, pt: 0.8, color: look.headFill ? LINE : brandHex }, none],
        },
      })),
    );
    heights.push((m.headerPt / 72) * scale);
  }
  for (const l of lines) {
    if (l.kind === 'band' || l.kind === 'title') {
      // group bands and record headings keep the brand's colours; only the font and size are the table's
      const band = l.kind === 'band';
      const fill = band ? (theme.bandFill ? tint(ctx.brandColor, 0.88) : undefined) : (l.style?.fill ?? tint(ctx.brandColor, 0.93));
      // a record heading is a size bigger, as in the PDF, once the table is styled (as in Word:
      // without a style it stays the table's size, as it always was here)
      const size = band || !look.styled ? fontSize : m.titleSize * scale;
      rows.push([
        {
          text: fitText(l.text, area.w * 72 - padX, size, m.charEm, true),
          options: {
            colspan: cols,
            bold: true,
            ...(size !== fontSize ? { fontSize: size } : {}),
            color: !band && l.style?.color ? hex(l.style.color) : inkHex,
            ...(fill ? { fill: { color: hex(fill) } } : {}),
            border: [none, none, band && !theme.bandFill ? { type: 'solid' as const, pt: 0.6, color: brandHex } : none, none],
          },
        },
      ]);
    } else {
      const total = l.role === 'total' || l.role === 'grand';
      rows.push(
        l.cells.map((c, i): PptxGenJS.TableCell => ({
          text: fitText(c.text, colW[i] * 72 - padX, fontSize, m.charEm, !!c.style?.bold || total),
          options: {
            // a conditional format's colour wins, then a Form label stays muted, then the table's text colour
            color: hex(c.style?.color ?? (c.label ? MUTED : bodyText)),
            ...(c.style?.fill ? { fill: { color: hex(c.style.fill) } } : l.stripe && look.stripes ? { fill: { color: ZEBRA } } : {}),
            ...(c.style?.bold || total ? { bold: true } : {}),
            ...(c.doubleUnderline ? { underline: { style: 'dbl' as const } } : {}),
            align: c.align,
            border: [total ? { type: 'solid' as const, pt: 0.6, color: LINE } : none, none, rowLine, none],
          },
        })),
      );
    }
    heights.push(rowH);
  }
  if (!rows.length) return;
  // the font and size on the table too, so an empty cell doesn't fall back to PowerPoint's 18 pt Arial
  slide.addTable(rows, { x: area.x, y: area.y, w: area.w, colW, rowH: heights, fontSize, fontFace: TABLE_FONTS[look.font].office, margin, valign: 'middle', autoPage: false });
}

/** A placed chart: PowerPoint's own chart (editable), else Tableau's picture or the chart's picture, fitted to the box. */
function placedChart(pptx: PptxGenJS, slide: PptxGenJS.Slide, item: PlacedItem, area: { x: number; y: number; w: number; h: number }, images: ChartImages, failed: Set<ChartModel>, scale: number): void {
  const chart = item.data.chart!;
  if (!chart.model && chart.table) {
    placedCrossTable(slide, chart.table, area, scale);
    return;
  }
  if (!chart.model && chart.picture) {
    const pic = chart.picture;
    let native = false;
    try {
      if (pic.pie) native = pieChart(pptx, slide, pic.pie, area);
      else if (pic.scatter) native = scatterChart(pptx, slide, pic.scatter, area);
    } catch (err) {
      console.warn(`[PixelPrint] PowerPoint chart "${pic.title}": ${err instanceof Error ? err.message : String(err)}`);
    }
    if (!native && pic.png) slide.addImage({ data: `image/png;base64,${pic.png.base64}`, ...fitInBox(pic.png, area), altText: `Chart: ${pic.title}${pic.treemap ? ' ' + treemapMarker(pic.treemap.key!) : ''}` });
    return;
  }
  const m = chart.model;
  if (!m) {
    slide.addText(`Chart not drawn: ${chart.problem ?? 'it could not be built'}`, { ...area, h: 0.3, fontSize: 9, italic: true, color: MUTED, fontFace: FONT, margin: 0, valign: 'top' });
    return;
  }
  const panels = m.panels ? panelModels(m) : undefined;
  const points = Math.max(...(panels ?? [m]).map((p) => p.categories.length * p.series.length));
  const labelled = m.labels && points <= MAX_LABELLED_POINTS;
  const png = images.get(m);
  if (png) {
    slide.addImage({ data: `image/png;base64,${png.base64}`, ...fitInBox(png, area), altText: `Chart: ${m.title}` });
    return;
  }
  try {
    if (panels) panelGrid(pptx, slide, m, panels, area, labelled);
    else nativeChart(pptx, slide, m, area, labelled);
  } catch {
    failed.add(m); // drawn again as a picture (this build is thrown away)
  }
}

/** A Tableau text or highlight table at its box (the rows that fit; highlight fills kept). */
function placedCrossTable(slide: PptxGenJS.Slide, t: CrossTable, area: { x: number; y: number; w: number; h: number }, _scale: number): void {
  // sized to its block as in the PDF: the largest text size at which every column and as many rows as possible fit
  const f = fitCrossTable(t, area.w * 72, area.h * 72);
  const { fontSize } = f;
  const none = { type: 'none' as const };
  const border = { type: 'solid' as const, pt: 0.5, color: LINE };
  const cell = (text: string, align: 'left' | 'right' | 'center', o: PptxGenJS.TableCellProps = {}): PptxGenJS.TableCell => ({ text, options: { bold: true, color: '1F2933', fontSize, fontFace: FONT, align, valign: 'bottom', border: [none, none, border, none], ...o } });
  const table: PptxGenJS.TableRow[] = [];
  const nCol = f.widths.length;
  if (f.colField) table.push([...[...Array(f.keyCols).keys()].map(() => cell('', 'left', { border: [none, none, none, none] })), cell(f.colField, 'center', { colspan: nCol - f.keyCols, border: [none, none, none, none] })]);
  table.push(f.heads.map((h, j) => cell(h, j >= f.keyCols ? 'right' : 'left')));
  for (const r of f.rows) {
    table.push(r.map((c): PptxGenJS.TableCell => ({ text: c.text, options: { color: hex(c.ink ?? '#1F2933'), fontSize, fontFace: FONT, align: c.right ? 'right' : 'left', border: [none, none, border, none], ...(c.fill ? { fill: { color: hex(c.fill) } } : {}) } })));
  }
  const rowH = (fontSize * 1.17 + 2 * f.padY + 0.5) / 72;
  const pad = [f.padY / 72, f.padX / 72, f.padY / 72, f.padX / 72];
  slide.addTable(table, { x: area.x, y: area.y, w: area.w, colW: f.widths.map((w) => w / 72), rowH, margin: pad as [number, number, number, number], autoPage: false });
  const lines = [f.more ? `+${f.more.toLocaleString('en-US')} more row${f.more === 1 ? '' : 's'}` : '', f.note].filter(Boolean);
  if (lines.length) {
    const used = rowH * (f.rows.length + 1) + (f.colField ? rowH : 0) + (f.heads.some((h) => h.includes('\n')) ? fontSize * 1.17 / 72 : 0);
    slide.addText(lines.join('\n'), { x: area.x, y: Math.min(area.y + used, area.y + area.h - (lines.length * 9) / 72), w: area.w, h: (lines.length * 9) / 72, fontSize: 6.5, italic: true, color: MUTED, fontFace: FONT, margin: 0, valign: 'top', fit: 'none', wrap: false });
  }
}

/** A pie as PowerPoint's own pie chart: slices in Tableau's colours, percentages on them, the legend on the right. */
function pieChart(pptx: PptxGenJS, slide: PptxGenJS.Slide, p: PieData, box: { x: number; y: number; w: number; h: number }): boolean {
  slide.addChart(pptx.ChartType.pie, [{ name: p.measure, labels: p.slices.map((s) => s.label), values: p.slices.map((s) => s.value) }], {
    ...box,
    chartColors: p.slices.map((s) => hex(s.color)),
    showLegend: true,
    legendPos: 'r',
    legendFontSize: 10,
    legendFontFace: FONT,
    showPercent: true,
    showValue: false,
    dataLabelColor: 'FFFFFF',
    dataLabelFontSize: 9,
    dataLabelPosition: 'bestFit',
    firstSliceAng: 0,
    dataBorder: { pt: 1, color: 'FFFFFF' },
  } as PptxGenJS.IChartOpts);
  return true;
}

/** A scatter plot as PowerPoint's own XY chart: one series per colour, markers only, axes titled with the measures. */
function scatterChart(pptx: PptxGenJS, slide: PptxGenJS.Slide, s: ScatterData, box: { x: number; y: number; w: number; h: number }): boolean {
  // pptxgenjs shares one X column between the series: each series has its own rows, blank elsewhere
  const xs = s.groups.flatMap((g) => g.points.map((p) => p.x));
  let at = 0;
  const series = s.groups.map((g) => {
    const values: Array<number | null> = xs.map(() => null);
    g.points.forEach((p, k) => (values[at + k] = p.y));
    at += g.points.length;
    return { name: g.name, values: values as number[] };
  });
  slide.addChart(pptx.ChartType.scatter, [{ name: s.xTitle, values: xs }, ...series], {
    ...box,
    chartColors: s.groups.map((g) => hex(g.color)),
    lineSize: 0,
    lineDataSymbol: 'circle',
    lineDataSymbolSize: 7,
    showLegend: s.groups.length > 1,
    legendPos: 'r',
    legendFontSize: 10,
    legendFontFace: FONT,
    showValAxisTitle: true,
    valAxisTitle: s.yTitle,
    valAxisTitleFontSize: 10,
    valAxisTitleColor: MUTED,
    valAxisLabelFormatCode: s.yFormat,
    valAxisLabelFontSize: 9,
    valAxisLabelColor: MUTED,
    valGridLine: { color: 'E4E7EB', size: 0.5 },
    showCatAxisTitle: true,
    catAxisTitle: s.xTitle,
    catAxisTitleFontSize: 10,
    catAxisTitleColor: MUTED,
    catAxisLabelFormatCode: s.xFormat,
    catAxisLabelPos: 'low', // the x labels at the bottom, as Tableau has them, also with negative y values
    catAxisLabelFontSize: 9,
    catAxisLabelColor: MUTED,
    catGridLine: { style: 'none' },
    displayBlanksAs: 'gap',
  } as PptxGenJS.IChartOpts);
  return true;
}

function coverSlide(
  pptx: PptxGenJS,
  ctx: ReportContext,
  generated: string,
  logoData: string,
  logo: ReturnType<typeof decodeLogo>,
  brand: string,
  watermark?: () => readonly [string, PptxGenJS.TextPropsOptions],
): void {
  const s = pptx.addSlide(); // no master: no header bar, no slide number on the cover
  if (watermark) s.addText(...watermark());
  s.addShape(pptx.ShapeType.rect, { x: SIDE, y: 0.7, w: W - 2 * SIDE, h: 0.08, fill: { color: brand }, line: { color: brand } });
  const big = fitLogo(logo, 3.2, 1.1);
  s.addImage({ data: logoData, x: SIDE, y: 1.2, w: big.width, h: big.height });
  s.addText(ctx.title, { x: SIDE, y: 2.7, w: W - 2 * SIDE, h: 0.9, fontSize: 36, bold: true, color: hex(brandTextColor(ctx.brandColor)), fontFace: FONT });
  let y = 3.6;
  if (ctx.subtitle) {
    s.addText(ctx.subtitle, { x: SIDE, y, w: W - 2 * SIDE, h: 0.5, fontSize: 18, color: MUTED, fontFace: FONT });
    y += 0.6;
  }
  const note = (ctx.coverNote ?? '').trim();
  if (note) {
    const lines = note.split(/\r?\n/);
    s.addText(note, { x: SIDE, y: y + 0.2, w: W - 2 * SIDE, h: 0.32 * lines.length + 0.1, fontSize: 14, color: '1F2933', fontFace: FONT, valign: 'top' });
    y += 0.32 * lines.length + 0.4;
  }
  s.addShape(pptx.ShapeType.line, { x: SIDE, y: y + 0.3, w: 2.4, h: 0, line: { color: LINE, width: 1 } });
  s.addText(`Generated ${generated}\nPixelPrint`, { x: SIDE, y: y + 0.4, w: 8, h: 0.6, fontSize: 11, color: MUTED, fontFace: FONT, valign: 'top' });
}

function contentsSlide(pptx: PptxGenJS, entries: ContentsEntry[], brand: string, continued: boolean): PptxGenJS.Slide {
  const s = pptx.addSlide({ masterName: MASTER });
  s.addText(continued ? 'Contents (continued)' : 'Contents', { x: SIDE, y: BODY_TOP, w: 8, h: 0.5, fontSize: 22, bold: true, color: brand, fontFace: FONT });
  const rows: PptxGenJS.TableRow[] = entries.map((e) => [
    { text: (e.indent ? '      ' : '') + e.text, options: { hyperlink: { slide: e.slide }, bold: !e.indent, color: e.indent ? '2B6CB0' : brand } },
    { text: String(e.slide), options: { align: 'right', color: MUTED, hyperlink: { slide: e.slide } } },
  ]);
  s.addTable(rows, { x: SIDE, y: BODY_TOP + 0.65, w: W - 2 * SIDE, colW: [W - 2 * SIDE - 1.2, 1.2], fontSize: 13, fontFace: FONT, rowH: 0.34, border: { type: 'none' } });
  return s;
}

function sheetSlide(pptx: PptxGenJS, ctx: ReportContext, s: SheetSlide, generated: string, colW: number[], fontSize: number, brand: string): void {
  const slide = pptx.addSlide({ masterName: MASTER });
  const m = s.model;
  const y = slideHead(slide, ctx, { title: m.title, count: m.rowCount, filters: m.filters, noFiltersText: m.noFiltersText }, s.first, generated);
  if (s.rows.length === 0) return;
  slide.addTable(
    s.rows.map((r) => r.cells),
    {
      x: SIDE,
      y,
      w: colW.reduce((a, b) => a + b, 0),
      colW,
      rowH: s.rows.map((r) => r.height),
      fontSize,
      fontFace: FONT,
      margin: [0.03, 0.05, 0.03, 0.05],
      // 6e: classic keeps the cell grid; modern and minimal set their lines per cell
      border: themeOf(ctx.theme).rowLines === 'all' ? { type: 'solid', pt: 0.5, color: LINE } : { type: 'none' },
      valign: 'middle',
    },
  );
  void brand;
}

type HeadInfo = Pick<SheetModel, 'filters' | 'noFiltersText'>;

/** Sheet title, subtitle, "Generated …" and filters (first slide) or "(continued)"; returns where content starts. */
function slideHead(slide: PptxGenJS.Slide, ctx: ReportContext, info: HeadInfo & { title: string; count: number }, first: boolean, generated: string): number {
  let y = BODY_TOP;
  if (first) {
    slide.addText(info.title, { x: SIDE, y, w: W - 2 * SIDE, h: 0.42, fontSize: 20, bold: true, color: '1F2933', fontFace: FONT });
    y += 0.42;
    if (ctx.subtitle) {
      slide.addText(ctx.subtitle, { x: SIDE, y, w: W - 2 * SIDE, h: 0.28, fontSize: 11, color: MUTED, fontFace: FONT });
      y += 0.28;
    }
    slide.addText(`Generated ${generated} · ${info.count.toLocaleString(REPORT_LOCALE)} rows`, { x: SIDE, y, w: W - 2 * SIDE, h: 0.26, fontSize: 9, color: MUTED, fontFace: FONT });
    y += 0.3;
    const block = filterBlockHeight(info, ctx);
    slide.addText(filterLines(info, ctx), { x: SIDE, y, w: W - 2 * SIDE, h: block, fontSize: 9, fontFace: FONT, valign: 'top', lineSpacing: FILTER_LINE * 72 });
    return y + block + 0.12;
  }
  slide.addText(`${info.title} (continued)`, { x: SIDE, y, w: W - 2 * SIDE, h: 0.36, fontSize: 14, bold: true, color: '1F2933', fontFace: FONT });
  return y + 0.42;
}

/** Content top on a sheet's first slide: must match slideHead exactly. */
function firstContentTop(info: HeadInfo, ctx: ReportContext): number {
  return BODY_TOP + 0.42 + (ctx.subtitle ? 0.28 : 0) + 0.3 + filterBlockHeight(info, ctx) + 0.12;
}

const FILTER_LINE = 0.19; // inches per line in the filters block (9 pt)

/** Lines in the filters block: heading, each filter (or "No filters…"), parameters heading + each. */
function filterBlockHeight(m: HeadInfo, ctx: ReportContext): number {
  const lines = 1 + Math.max(1, m.filters.length) + (ctx.parameters.length ? 1 + ctx.parameters.length : 0);
  return lines * FILTER_LINE + 0.06;
}

/** "Filters applied" + parameters as rich-text lines (label grey, value dark). */
function filterLines(m: HeadInfo, ctx: ReportContext): PptxGenJS.TextProps[] {
  const line = (label: string, value: string, muted: boolean): PptxGenJS.TextProps[] => [
    { text: `${label}: `, options: { color: MUTED } },
    { text: value, options: { color: muted ? MUTED : '1F2933', breakLine: true } },
  ];
  const out: PptxGenJS.TextProps[] = [{ text: 'Filters applied   ', options: { bold: true, color: hex(brandTextColor(ctx.brandColor)) } }];
  if (m.filters.length === 0) out.push({ text: m.noFiltersText, options: { color: MUTED, breakLine: true } });
  else out.push({ text: '', options: { breakLine: true } }, ...m.filters.flatMap((f) => line(f.field, f.value, f.muted)));
  if (ctx.parameters.length) {
    out.push({ text: 'Parameters', options: { bold: true, color: hex(brandTextColor(ctx.brandColor)), breakLine: true } });
    out.push(...ctx.parameters.flatMap((p) => line(p.name, p.value, false)));
  }
  return out;
}

interface Plan {
  slides: SheetSlide[];
  groupStarts: Array<{ text: string; slideIndex: number }>;
  colW: number[];
  fontSize: number;
}

/**
 * Split a sheet's rows over slides; the header row repeats on each. `continued`: a chart
 * slide already showed the sheet's heading and filters, so every table slide is a
 * "(continued)" one (5c-2).
 */
function paginate(m: SheetModel, ctx: ReportContext, continued = false): Plan {
  const tableW = W - 2 * SIDE;
  const colW = shareWidths(m, Math.round(tableW * 100), 45).map((x) => x / 100);
  const fontSize = m.headers.length > 10 ? 7 : m.headers.length > 6 ? 8 : 9;
  const charW = fontSize * 0.0075; // inches per character (Calibri ≈ 0.54 em)
  const lineH = fontSize * 0.0185; // inches per line incl. leading (a little generous: overflow is worse than a gap)
  // 6e: a theme with more padding (modern) gets taller rows; text stays centred in them
  const air = (Math.max(0, themeOf(ctx.theme).padY - 2.5) * 2) / 72;
  const heightOf = (texts: string[]) => {
    const lines = Math.max(1, ...texts.map((t, i) => Math.ceil(Math.max(1, t.length) * charW / Math.max(0.2, colW[i] - 0.1))));
    return lines * lineH + 0.08 + air;
  };
  const brand = hex(ctx.brandColor);
  const tint88 = tint(ctx.brandColor, 0.88);
  const theme = themeOf(ctx.theme); // 6e
  const tint93 = tint(ctx.brandColor, 0.93);

  const header: Row = {
    kind: 'header',
    height: heightOf(m.headers),
    // 6e: filled brand header, or brand text over a rule (minimal)
    cells: m.headers.map((h, i) => ({
      text: h,
      options: theme.headerFill
        ? { bold: true, color: hex(contrastText(ctx.brandColor)), fill: { color: brand }, align: m.numeric[i] ? 'right' : 'left' }
        : { bold: true, color: hex(brandTextColor(ctx.brandColor)), align: m.numeric[i] ? 'right' : 'left', border: [{ type: 'none' }, { type: 'none' }, { type: 'solid', pt: 1.5, color: brand }, { type: 'none' }] },
    })),
  };
  const toCells = (cells: ModelCell[], zebra: boolean, total: boolean): PptxGenJS.TableCell[] =>
    cells.map((c) => ({
      text: c.text,
      options: {
        align: c.align,
        bold: total || !!c.style?.bold,
        color: c.style?.color ? hex(c.style.color) : '1F2933',
        ...(c.doubleUnderline ? { underline: { style: 'dbl' as const } } : {}), // 6f accounting totals
        // plain rows get no fill, so the watermark (on the slide master, behind) shows through them
        ...(c.style?.fill || (total && theme.headerFill) || (zebra && theme.zebra) ? { fill: { color: c.style?.fill ? hex(c.style.fill) : total ? tint93 : ZEBRA } } : {}),
        ...(total
          ? { border: [{ type: 'solid', pt: 1, color: brand }, { type: 'none' }, { type: 'solid', pt: 0.5, color: LINE }, { type: 'none' }] }
          : theme.rowLines === 'light'
            ? { border: [{ type: 'none' }, { type: 'none' }, { type: 'solid', pt: 0.5, color: 'E9EDF1' }, { type: 'none' }] }
            : {}),
      },
    }));

  // the sequence of rows, groups marked
  const items: Array<{ row: Row; groupStart?: string; breakBefore?: boolean }> = [];
  m.groups.forEach((g, gi) => {
    if (g.band) {
      items.push({
        groupStart: `${g.band.label}: ${g.band.value}`,
        breakBefore: m.pageBreakPerGroup && gi > 0,
        row: {
          kind: 'band',
          height: lineH + 0.12,
          cells: [
            {
              text: [
                { text: `${g.band.label}: `, options: { color: MUTED } },
                { text: g.band.value, options: { bold: true, color: '1F2933' } },
                { text: `  ·  ${g.band.rows.toLocaleString(REPORT_LOCALE)} rows`, options: { color: MUTED } },
              ],
              // minimal: no fill and no rule (a merged cell's border covers only its first column; the header's rule follows)
              options: { colspan: m.headers.length, ...(theme.bandFill ? { fill: { color: tint88 } } : {}) },
            },
          ],
        },
      });
    }
    g.rows.forEach((r, ri) => items.push({ row: { kind: 'data', height: heightOf(r.map((c) => c.text)), cells: toCells(r, ri % 2 === 1, false) } }));
    if (g.total) items.push({ row: { kind: 'total', height: heightOf(g.total.map((c) => c.text)), cells: toCells(g.total, false, true) } });
  });
  if (m.grand) items.push({ row: { kind: 'total', height: heightOf(m.grand.map((c) => c.text)), cells: toCells(m.grand, false, true) } });

  // first slide has title + meta + filters above the table
  const firstTop = firstContentTop(m, ctx);
  const nextTop = BODY_TOP + 0.42;

  const slides: SheetSlide[] = [{ model: m, first: !continued, rows: [header] }];
  const groupStarts: Plan['groupStarts'] = [];
  let used = (continued ? nextTop : firstTop) + header.height;
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    // a band must not be the last row on a slide: keep it with its first data row
    const need = it.row.height + (it.row.kind === 'band' ? (items[i + 1]?.row.height ?? 0) : 0);
    const current = slides[slides.length - 1];
    const hasContent = current.rows.length > 1;
    if (hasContent && (it.breakBefore || used + need > BODY_BOTTOM)) {
      slides.push({ model: m, first: false, rows: [header] });
      used = nextTop + header.height;
    }
    if (it.groupStart) groupStarts.push({ text: it.groupStart, slideIndex: slides.length - 1 });
    slides[slides.length - 1].rows.push(it.row);
    used += it.row.height;
  }
  if (items.length === 0) slides[0].rows.push({ kind: 'data', height: 0.3, cells: [{ text: 'No data for the current filters', options: { colspan: Math.max(1, m.headers.length), color: MUTED, italic: true } }] });
  return { slides, groupStarts, colW, fontSize };
}

// ---------- 5f: Form layout ----------

type FormBlock =
  | { kind: 'band'; text: [string, string, string]; height: number }
  | { kind: 'record'; title?: string; titleColor: string; titleFill: string; rows: PptxGenJS.TableRow[]; rowH: number[]; height: number };
interface FormSlide {
  first: boolean;
  blocks: FormBlock[];
}
interface FormPlan {
  head: HeadInfo & { title: string; count: number };
  slides: FormSlide[];
  groupStarts: Array<{ text: string; slideIndex: number }>;
  colW: number[];
}

const FORM_FONT = 10;
const FORM_TITLE_H = 0.34;
const FORM_GAP = 0.14;

/** Records stacked down the slide; a record never splits; "one record per slide" honoured. */
function paginateForm(m: FormModel, ctx: ReportContext, continued = false): FormPlan {
  const tableW = W - 2 * SIDE;
  const pairW = tableW / m.perLine;
  const longest = Math.max(6, ...m.groups.flatMap((g) => g.records.flatMap((r) => r.fields.map((f) => f.label.length))));
  const labelW = Math.min(pairW * 0.5, Math.max(pairW * 0.25, longest * 0.068 + 0.15)); // 9 pt labels
  const colW = Array.from({ length: m.perLine }, () => [labelW, pairW - labelW]).flat();
  // estimated cell height for a text at a font size (labels are 1 pt smaller than values)
  const height = (text: string, w: number, size: number) =>
    Math.ceil((Math.max(1, text.length) * size * 0.0075) / Math.max(0.2, w - 0.1)) * size * 0.0185 + 0.08;

  const blocks: Array<{ block: FormBlock; groupStart?: string; breakBefore: boolean }> = [];
  m.groups.forEach((g, gi) => {
    if (g.band) {
      blocks.push({
        groupStart: `${g.band.label}: ${g.band.value}`,
        breakBefore: m.pageBreak && gi > 0,
        block: { kind: 'band', text: [`${g.band.label}: `, g.band.value, `  ·  ${g.band.rows.toLocaleString(REPORT_LOCALE)} records`], height: 0.36 },
      });
    }
    g.records.forEach((r, ri) => {
      const fill = r.titleStyle?.fill ? hex(r.titleStyle.fill) : undefined; // a row rule colours the whole record
      const lines = formLines(r.fields, m.perLine);
      const rowH = lines.map((line) => Math.max(...line.flatMap((f, k) => [height(f.label, colW[k * 2], FORM_FONT - 1), height(f.text, colW[k * 2 + 1], FORM_FONT)])));
      const rows: PptxGenJS.TableRow[] = lines.map((line) =>
        Array.from({ length: m.perLine }).flatMap((_, k): PptxGenJS.TableCell[] => {
          const f = line[k];
          const base = fill ? { fill: { color: fill } } : {};
          return [
            { text: f?.label ?? '', options: { color: MUTED, fontSize: FORM_FONT - 1, ...base } },
            {
              text: f?.text ?? '',
              options: {
                color: f?.style?.color ? hex(f.style.color) : '1F2933',
                bold: !!f?.style?.bold,
                ...(f?.style?.fill ? { fill: { color: hex(f.style.fill) } } : base),
              },
            },
          ];
        }),
      );
      blocks.push({
        // one record per slide: every record but the first of the sheet (or of a group whose band already broke)
        breakBefore: m.pageBreak && !(ri === 0 && (!!g.band || gi === 0)),
        block: {
          kind: 'record',
          title: r.title,
          titleColor: r.titleStyle?.color ? hex(r.titleStyle.color) : hex(brandTextColor(ctx.brandColor)),
          titleFill: fill ?? tint(ctx.brandColor, 0.93),
          rows,
          rowH,
          height: (r.title !== undefined ? FORM_TITLE_H : 0) + rowH.reduce((a, b) => a + b, 0) + FORM_GAP,
        },
      });
    });
  });

  const slides: FormSlide[] = [{ first: !continued, blocks: [] }];
  const groupStarts: FormPlan['groupStarts'] = [];
  let used = continued ? BODY_TOP + 0.42 : firstContentTop(m, ctx);
  for (let i = 0; i < blocks.length; i++) {
    const { block, groupStart, breakBefore } = blocks[i];
    const need = block.height + (block.kind === 'band' ? (blocks[i + 1]?.block.height ?? 0) : 0); // a band stays with its first record
    const current = slides[slides.length - 1];
    if (current.blocks.length > 0 && (breakBefore || used + need > BODY_BOTTOM)) {
      slides.push({ first: false, blocks: [] });
      used = BODY_TOP + 0.42;
    }
    if (groupStart) groupStarts.push({ text: groupStart, slideIndex: slides.length - 1 });
    slides[slides.length - 1].blocks.push(block);
    used += block.height;
  }
  return {
    head: { title: m.title, count: m.recordCount, filters: m.filters, noFiltersText: m.noFiltersText },
    slides,
    groupStarts,
    colW,
  };
}

function formSlide(pptx: PptxGenJS, ctx: ReportContext, plan: FormPlan, s: FormSlide, generated: string): void {
  const slide = pptx.addSlide({ masterName: MASTER });
  let y = slideHead(slide, ctx, plan.head, s.first, generated);
  const tableW = W - 2 * SIDE;
  for (const b of s.blocks) {
    if (b.kind === 'band') {
      slide.addText(
        [
          { text: b.text[0], options: { color: MUTED } },
          { text: b.text[1], options: { bold: true, color: '1F2933' } },
          { text: b.text[2], options: { color: MUTED } },
        ],
        { x: SIDE, y, w: tableW, h: 0.3, fontSize: 11, fontFace: FONT, fill: { color: tint(ctx.brandColor, 0.88) }, margin: [0, 0.08, 0, 0.08] },
      );
      y += b.height;
      continue;
    }
    if (b.title !== undefined) {
      slide.addText(b.title, { x: SIDE, y, w: tableW, h: FORM_TITLE_H - 0.04, fontSize: 12, bold: true, color: b.titleColor, fontFace: FONT, fill: { color: b.titleFill }, margin: [0, 0.08, 0, 0.08] });
      slide.addShape(pptx.ShapeType.line, { x: SIDE, y: y + FORM_TITLE_H - 0.04, w: tableW, h: 0, line: { color: hex(ctx.brandColor), width: 1 } });
    }
    if (b.rows.length) {
      slide.addTable(b.rows, {
        x: SIDE,
        y: y + (b.title !== undefined ? FORM_TITLE_H : 0),
        w: tableW,
        colW: plan.colW,
        rowH: b.rowH,
        fontSize: FORM_FONT,
        fontFace: FONT,
        margin: [0.03, 0.05, 0.03, 0.05],
        border: [{ type: 'none' }, { type: 'none' }, { type: 'solid', pt: 0.5, color: LINE }, { type: 'none' }],
        valign: 'middle',
      });
    }
    y += b.height;
  }
}

// ---------- Tableau visual: text and highlight tables, as native (editable) tables ----------

/** Body rows of a cross table per slide: the first slide also carries the sheet's heading. */
const CROSS_ROWS_FIRST = 12;
const CROSS_ROWS_MORE = 16;

/** The table's rows split over slides. */
function crossPages(t: CrossTable): Array<CrossTable['rows']> {
  const pages: Array<CrossTable['rows']> = [];
  let i = 0;
  while (i < t.rows.length || pages.length === 0) {
    const n = pages.length === 0 ? CROSS_ROWS_FIRST : CROSS_ROWS_MORE;
    pages.push(t.rows.slice(i, i + n));
    i += n;
  }
  return pages;
}

/**
 * A Tableau text or highlight table as a real PowerPoint table (click into it, edit, restyle):
 * the column field over its values, the row fields down the side, Tableau's formatted numbers,
 * highlight colours as cell fills. The header rows repeat on every slide.
 */
function crossTableSlides(pptx: PptxGenJS, ctx: ReportContext, head: HeadInfo & { title: string; count: number }, t: CrossTable, first: boolean, generated: string): void {
  const pages = crossPages(t);
  const nRow = Math.max(1, t.rowFields.length);
  const nCol = t.colKeys.length;
  const fontSize = nCol > 12 ? 9 : nCol > 8 ? 10 : 12;
  // widths: headers by their longest text, values evenly; at most the slide's width
  const longest = (xs: string[]) => Math.max(4, ...xs.map((x) => x.length));
  const rowW = [...Array(nRow).keys()].map((k) => longest([t.rowFields[k] ?? '', ...t.rows.map((r) => r.keys[k] ?? '')]) * fontSize * 0.0085 + 0.25);
  const valW = longest([...t.colKeys, ...t.rows.flatMap((r) => r.cells.map((c) => c?.text ?? ''))]) * fontSize * 0.0085 + 0.3;
  const want = rowW.reduce((a, b) => a + b, 0) + valW * nCol;
  const k = Math.min(1, (W - 2 * SIDE) / want);
  const colW = [...rowW.map((w) => w * k), ...Array(nCol).fill(valW * k)];
  const border: PptxGenJS.BorderProps = { type: 'solid', pt: 0.5, color: LINE };
  const none: PptxGenJS.BorderProps = { type: 'none' };
  const headCell = (text: string, align: 'left' | 'right' | 'center', o: Partial<PptxGenJS.TableCellProps> = {}): PptxGenJS.TableCell => ({
    text,
    options: { bold: false, color: '1F2933', fontSize, fontFace: FONT, align, valign: 'bottom', border: [none, none, border, none], ...o },
  });
  const zebra = (ri: number) => (!t.highlight && ri % 2 === 1 ? { fill: { color: ZEBRA } } : {});
  pages.forEach((rows, pi) => {
    const slide = pptx.addSlide({ masterName: MASTER });
    let y = slideHead(slide, ctx, head, first && pi === 0, generated);
    if (pi === 0) {
      slide.addText(t.title, { x: SIDE, y, w: W - 2 * SIDE, h: 0.3, fontSize: 13, bold: true, color: '1F2933', fontFace: FONT, margin: 0 });
      y += 0.36;
    }
    const table: PptxGenJS.TableRow[] = [];
    if (t.colField) {
      table.push([
        ...[...Array(nRow).keys()].map(() => headCell('', 'left', { border: [none, none, none, none] })),
        headCell(t.colField, 'center', { colspan: nCol, border: [none, none, none, none] }),
      ]);
    }
    table.push([...[...Array(nRow).keys()].map((i) => headCell(t.rowFields[i] ?? '', 'left')), ...t.colKeys.map((c) => headCell(c, 'right'))]);
    rows.forEach((r, ri) =>
      table.push([
        ...[...Array(nRow).keys()].map((i): PptxGenJS.TableCell => ({
          text: r.keys[i] ?? '',
          options: { color: '1F2933', fontSize, fontFace: FONT, align: 'left', border: [none, none, border, none], ...zebra(ri) },
        })),
        ...r.cells.map((c): PptxGenJS.TableCell => ({
          text: c?.text ?? '',
          options: {
            color: hex(c?.ink ?? '#1F2933'),
            fontSize,
            fontFace: FONT,
            align: isNumericCell(c) ? 'right' : 'left',
            border: [none, none, border, none],
            ...(c?.fill ? { fill: { color: hex(c.fill) } } : zebra(ri)),
          },
        })),
      ]),
    );
    const rowH = fontSize / 72 + 0.14;
    slide.addTable(table, { x: SIDE, y, colW, rowH, margin: [0.04, 0.08, 0.04, 0.08], autoPage: false });
    const bottom = y + table.length * rowH + 0.08;
    if (pi === pages.length - 1) {
      t.notes.forEach((n, i) =>
        slide.addText(n, { x: SIDE, y: Math.min(BODY_BOTTOM - 0.22, bottom + i * 0.22), w: W - 2 * SIDE, h: 0.22, fontSize: 9, italic: true, color: MUTED, fontFace: FONT, margin: 0 }),
      );
    }
    if (pages.length > 1) {
      const from = pi === 0 ? 1 : CROSS_ROWS_FIRST + (pi - 1) * CROSS_ROWS_MORE + 1;
      slide.addText(`${t.title}: rows ${from}–${from + rows.length - 1} of ${t.rows.length}`, { x: SIDE, y: BODY_BOTTOM - 0.02, w: W - 2 * SIDE, h: 0.2, fontSize: 8, color: MUTED, fontFace: FONT, margin: 0, align: 'right' });
    }
  });
}

// ---------- 5c-2: native charts ----------

/** Above this many labelled points PowerPoint's value labels (which can't hide overlaps) are left out. */
const MAX_LABELLED_POINTS = 60;
/** Category labels we aim for across the chart's width (PowerPoint skips the rest). */
const MAX_CATEGORY_LABELS = 20;

/**
 * A chart slide: the sheet's heading and filters when it opens the sheet (else "(continued)"),
 * the chart's title and caption, a native chart filling the rest, and the model's notes.
 */
function chartSlide(
  pptx: PptxGenJS,
  ctx: ReportContext,
  head: HeadInfo & { title: string; count: number },
  chart: { model?: ChartModel; picture?: ChartPicture },
  first: boolean,
  generated: string,
  images: ChartImages,
  failed: Set<ChartModel>,
): void {
  const slide = pptx.addSlide({ masterName: MASTER });
  let y = slideHead(slide, ctx, head, first, generated);
  const w = W - 2 * SIDE;
  if (!chart.model) {
    // "Tableau visual from the sheet": Tableau's drawing, as a picture
    const pic = chart.picture!;
    slide.addText(pic.title, { x: SIDE, y, w, h: 0.3, fontSize: 13, bold: true, color: '1F2933', fontFace: FONT, margin: 0 });
    y += 0.36;
    const h = Math.max(1.6, BODY_BOTTOM - y - pic.notes.length * 0.22 - 0.04);
    // a pie or a scatter plot: PowerPoint's own chart (the picture only if it can't be written)
    let native = false;
    try {
      if (pic.pie) native = pieChart(pptx, slide, pic.pie, { x: SIDE, y, w, h });
      else if (pic.scatter) native = scatterChart(pptx, slide, pic.scatter, { x: SIDE, y, w, h });
    } catch (err) {
      console.warn(`[PixelPrint] PowerPoint chart "${pic.title}": ${err instanceof Error ? err.message : String(err)}`);
    }
    if (!native) slide.addImage({ data: `image/png;base64,${pic.png!.base64}`, ...fitInBox(pic.png!, { x: SIDE, y, w, h }), altText: `Chart: ${pic.title}${pic.treemap ? ' ' + treemapMarker(pic.treemap.key!) : ''}` });
    pic.notes.forEach((n, i) => slide.addText(n, { x: SIDE, y: y + h + 0.02 + i * 0.22, w, h: 0.22, fontSize: 9, italic: true, color: MUTED, fontFace: FONT, margin: 0 }));
    return;
  }
  const m = chart.model;
  slide.addText(m.title, { x: SIDE, y, w, h: 0.3, fontSize: 13, bold: true, color: '1F2933', fontFace: FONT, margin: 0 });
  y += 0.32;
  if (m.caption) {
    slide.addText(m.caption, { x: SIDE, y, w, h: 0.24, fontSize: 9, color: MUTED, fontFace: FONT, margin: 0 });
    y += 0.26;
  }
  // 5c-5 small multiples: labels count per panel
  const panels = m.panels ? panelModels(m) : undefined;
  const points = Math.max(...(panels ?? [m]).map((p) => p.categories.length * p.series.length));
  const labelled = m.labels && points <= MAX_LABELLED_POINTS;
  const png = images.get(m);
  const notes = [
    ...m.notes,
    ...(m.labels && !labelled && !png ? [`Value labels left out: ${points.toLocaleString(REPORT_LOCALE)} points${panels ? ' per chart' : ''} are too many to label (PowerPoint can't hide the ones that overlap)`] : []),
    ...(png ? ['This chart is a picture: it could not be written as an editable PowerPoint chart'] : []),
  ];
  const h = Math.max(1.6, BODY_BOTTOM - y - notes.length * 0.22 - 0.04);
  if (png) {
    // the native chart couldn't be written: the same chart as a picture
    slide.addImage({ data: `image/png;base64,${png.base64}`, ...fitInBox(png, { x: SIDE, y, w, h }), altText: `Chart: ${m.title}` });
  } else {
    try {
      if (panels) panelGrid(pptx, slide, m, panels, { x: SIDE, y, w, h }, labelled);
      else nativeChart(pptx, slide, m, { x: SIDE, y, w, h }, labelled);
    } catch (err) {
      failed.add(m); // drawn again as a picture (this build is thrown away)
      notes.push(`The chart couldn't be drawn in PowerPoint: ${err instanceof Error ? err.message : String(err)}`);
    }
  }
  notes.forEach((n, i) => slide.addText(n, { x: SIDE, y: y + h + 0.02 + i * 0.22, w, h: 0.22, fontSize: 9, italic: true, color: MUTED, fontFace: FONT, margin: 0 }));
}

/**
 * The ChartModel as a native PowerPoint chart (pptxgenjs): editable, with its data in an
 * embedded workbook (right-click → Edit Data). Series are grouped by how they're drawn and
 * by axis, since a combo chart is one chart per (type, axis). Office draws a horizontal bar
 * chart's first category at the bottom, so those categories are passed in reverse.
 */
/**
 * 5c-5 small multiples: one legend line (Office can't share a legend between charts), then a
 * grid of native charts, one per panel, each titled with its value, on the same scale (unless
 * "own scale"). All on the chart's one slide: up to 12 panels, 4 across.
 */
function panelGrid(pptx: PptxGenJS, slide: PptxGenJS.Slide, m: ChartModel, panels: ChartModel[], box: { x: number; y: number; w: number; h: number }, labelled: boolean): void {
  let top = box.y;
  const names = legendEntries(m);
  if (m.legend && names.length > 1) {
    slide.addText(
      names.flatMap(([name, color], i) => [
        { text: '■ ', options: { color: hex(color) } },
        { text: name + (i < names.length - 1 ? '     ' : ''), options: { color: '1F2933' } },
      ]),
      { x: box.x, y: top, w: box.w, h: 0.26, fontSize: 9, fontFace: FONT, margin: 0, valign: 'middle' },
    );
    top += 0.3;
  }
  const n = panels.length;
  const cols = n <= 2 ? n : n <= 4 ? 2 : n <= 9 ? 3 : 4;
  const rows = Math.ceil(n / cols);
  const gap = 0.12;
  const pw = (box.w - (cols - 1) * gap) / cols;
  const ph = (box.y + box.h - top - (rows - 1) * gap) / rows;
  // short panels get fewer value labels, or Office stacks them on top of each other
  const scales = m.panelOwnScale ? undefined : panelScales(m, ph < 1.3 ? 2 : 3);
  panels.forEach((p, k) => {
    const x = box.x + (k % cols) * (pw + gap);
    const y = top + Math.floor(k / cols) * (ph + gap);
    nativeChart(pptx, slide, p, { x, y, w: pw, h: ph }, labelled, { title: p.title, scales });
  });
}

/** Legend entries of a chart: one per split value (its colour), else one per measure. */
function legendEntries(m: ChartModel): Array<[string, string]> {
  const seen = new Map<string, string>();
  for (const s of m.series) if (!seen.has(s.split ?? s.name)) seen.set(s.split ?? s.name, s.color);
  return [...seen];
}

function nativeChart(
  pptx: PptxGenJS,
  slide: PptxGenJS.Slide,
  m: ChartModel,
  box: { x: number; y: number; w: number; h: number },
  labelled: boolean,
  panel?: { title: string; scales?: Array<{ min: number; max: number; step: number }> },
): void {
  const order = m.horizontal ? [...m.categoryLabels.keys()].reverse() : [...m.categoryLabels.keys()];
  const labels = order.map((i) => m.categoryLabels[i]);
  const twoAxes = m.axes.length > 1;
  const maxAbs = (axis: number) => axisMaxAbs(m, axis);
  // panels: the unit of the shared scale, so every panel writes $3M the same way (5c-5)
  const axisFormat = m.axes.map((a, i) => officeNumberFormat(a.style, panel?.scales ? scaleTop(panel.scales[i]) : maxAbs(i), m.negatives, false));
  const many = m.categories.length;
  const areas = m.series.filter((s) => s.kind === 'area').length;

  // one group per (kind, axis), in the order the series come
  const groups: Array<{ kind: ChartModel['series'][number]['kind']; axis: 0 | 1; series: ChartModel['series'] }> = [];
  for (const s of m.series) {
    const g = groups.find((x) => x.kind === s.kind && x.axis === s.axis);
    if (g) g.series.push(s);
    else groups.push({ kind: s.kind, axis: s.axis, series: [s] });
  }
  // columns drawn first, so lines and areas sit on top of them (Office draws in this order)
  groups.sort((a, b) => Number(b.kind === 'column') - Number(a.kind === 'column'));

  // Office sizes columns by the gap between clusters (% of one column). Aim for columns about
  // as wide as the PDF's (≤ 0.45 in alone, ≤ 0.25 in side by side): 3 months no longer give
  // 2.5-inch slabs. Plot width ≈ the chart minus its axes (and a legend on the right).
  const plotW = box.w - 1.6 - (m.legend && new Set(m.series.map((s) => s.name)).size > 6 ? 2.6 : 0);
  const gapWidth = (bars: number) => {
    const slot = (m.horizontal ? box.h - 0.6 : plotW) / Math.max(1, many);
    if (m.stacked) bars = 1; // a stack is one column wide
    const target = bars > 1 ? 0.25 : 0.45;
    return Math.round(Math.min(500, Math.max(30, (slot / target - bars) * 100)));
  };
  const groupOptions = (g: (typeof groups)[number]): PptxGenJS.IChartOpts => {
    const labelStyle = g.series[0].style;
    return {
      chartColors: g.series.map((s) => hex(s.color)),
      ...(g.kind === 'column' ? { barDir: m.horizontal ? 'bar' : 'col', barGrouping: m.stacked ? 'stacked' : 'clustered', ...(m.stacked ? { barOverlapPct: 100 } : {}), barGapWidthPct: gapWidth(g.series.length) } : {}),
      ...(g.kind === 'line' ? { lineSize: 1.5, lineDataSymbol: many <= 40 ? 'circle' : 'none', lineDataSymbolSize: 4 } : {}),
      ...(g.kind === 'area' ? { chartColorsOpacity: areas > 1 ? 35 : 50 } : {}),
      ...(labelled
        ? {
            showValue: true,
            dataLabelFormatCode: officeLabelFormat(labelStyle, g.series.flatMap((s) => s.values), m.negatives),
            dataLabelFontSize: 8,
            dataLabelColor: '1F2933',
            // Office allows a label position on columns and lines, NOT on areas: a <c:dLblPos>
            // in an area chart makes PowerPoint "find a problem" and refuse the file (G36)
            // stacked bars can't have labels outside their end (Office refuses the file)
            ...(g.kind === 'column' ? { dataLabelPosition: m.stacked ? 'ctr' : 'outEnd' } : g.kind === 'line' ? { dataLabelPosition: 't' } : {}),
          }
        : {}),
      ...(g.axis === 1 ? { secondaryValAxis: true, secondaryCatAxis: true } : {}),
    } as PptxGenJS.IChartOpts;
  };
  // missing points stay null: pptxgenjs writes them as blank cells (its typings say number[]),
  // which displayBlanksAs 'gap' shows as gaps
  const data = (g: (typeof groups)[number]) => g.series.map((s) => ({ name: s.name, labels, values: order.map((i) => s.values[i]) as number[] }));
  const typeOf = (kind: string) => (kind === 'column' ? pptx.ChartType.bar : kind === 'line' ? pptx.ChartType.line : pptx.ChartType.area);

  const valAxis = (i: number): PptxGenJS.IChartPropsAxisVal => ({
    valAxisLabelFormatCode: axisFormat[i],
    valAxisLabelFontSize: panel ? 7 : 9,
    valAxisLabelColor: MUTED,
    valAxisLabelFontFace: FONT,
    // panels: no axis titles (the caption names the axes), the shared scale (5c-5)
    showValAxisTitle: !panel,
    valAxisTitle: m.axes[i].title,
    ...(panel?.scales ? { valAxisMinVal: panel.scales[i].min, valAxisMaxVal: panel.scales[i].max, valAxisMajorUnit: panel.scales[i].step } : {}),
    valAxisTitleFontSize: 9,
    valAxisTitleColor: MUTED,
    valAxisLineShow: false,
    valGridLine: i === 0 ? { color: 'E4E7EB', size: 0.5 } : { style: 'none' },
  });
  const names = new Set(m.series.map((s) => s.name));
  const common: PptxGenJS.IChartOpts = {
    ...box,
    fontFace: FONT,
    displayBlanksAs: 'gap', // a missing day is a gap, as in the PDF, not a drop to zero
    showLegend: !panel && m.legend && names.size > 1,
    ...(panel ? { showTitle: true, title: panel.title, titleFontSize: 9, titleColor: '1F2933', titleFontFace: FONT } : {}),
    legendPos: names.size > 6 ? 'r' : 't',
    legendFontSize: 9,
    legendFontFace: FONT,
    legendColor: '1F2933',
    catAxisLabelFontSize: panel ? 7 : 9,
    catAxisLabelColor: MUTED,
    catAxisLabelFontFace: FONT,
    // about 20 labels across a full-width chart, fewer across a panel
    // horizontal bars: as many labels as fit down the chart (a 9 pt label needs ~12 pt), so they don't pile up
    catAxisLabelFrequency: String(Math.max(1, Math.ceil(many / (panel ? Math.max(2, Math.floor(box.w * 1.5)) : m.horizontal ? Math.max(2, Math.floor((box.h * 72 - 40) / 12)) : MAX_CATEGORY_LABELS)))),
    catAxisLineColor: 'CBD2D9',
    catGridLine: { style: 'none' },
  };

  if (groups.length === 1 && !twoAxes) {
    const g = groups[0];
    slide.addChart(typeOf(g.kind), data(g), { ...common, ...valAxis(0), ...groupOptions(g) });
    return;
  }
  // combo: one entry per group; two value axes when a measure sits on the right. For a combo
  // pptxgenjs reads the chart options from the SECOND argument (`data || opt`); its typings
  // say data: any[] (G35)
  const comboOptions: PptxGenJS.IChartOpts = {
    ...common,
    ...(twoAxes ? { valAxes: [valAxis(0), valAxis(1)], catAxes: [{ catAxisTitle: '' }, { catAxisHidden: true }] } : valAxis(0)),
  };
  slide.addChart(
    groups.map((g) => ({ type: typeOf(g.kind), data: data(g), options: groupOptions(g) })),
    comboOptions as unknown as unknown[],
  );
}

function hex(color: string): string {
  return color.replace('#', '').toUpperCase();
}

function tint(color: string, amount: number): string {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color);
  if (!m) return ZEBRA;
  return m.slice(1).map((x) => Math.round(parseInt(x, 16) + (255 - parseInt(x, 16)) * amount).toString(16).padStart(2, '0')).join('').toUpperCase();
}
