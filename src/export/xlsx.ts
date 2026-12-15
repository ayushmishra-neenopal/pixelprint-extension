import type { Workbook, Worksheet } from 'exceljs';
import { cleanColumnName, inferColumnFormat, inferNumberStyle, numberInText, valuesDisagreeWithText, numberStyleFormat, toExcelDate, withNegativeStyle, withZeroDash, type ColumnFormat } from '../report/columns';
import { filtersForSheet, fingerprint, formatGenerated, REPORT_LOCALE, NO_FILTERS_TEXT, type ReportContext } from '../report/context';
import { presetExcelFormat, presetKind } from '../report/formats';
import { brandTextColor, contrastText, ZERO_DASH } from '../report/template';
import { cellStyle, rowStyle } from '../report/conditional';
import { buildFormModel, formLines, type FormModel } from '../report/model';
import { themeOf } from '../report/theme';
import { groupSheet, totalLabelColumn, totalWording } from '../report/groups';
import type { Cell, SheetData } from '../tableau/sheets';
import { panelModels, panelScales, type ChartModel } from '../charts/model';
import { chartXml, colLetter, injectCharts, type ChartJob, type PlainChartJob, type TreemapJob } from './xlsxChart';
import { pieXml, scatterXml } from './xlsxShapes';
import { preparePictures, withChartImageFallback, type ChartImages, type ChartPng } from './chartImage';
import type { ChartPicture } from '../charts/model';
import type { CrossTable } from '../charts/crossTable';
import { placedCharts, type PlacedItem, type PlacedPlan } from './placed';
import { tableGrid, type TableGrid } from './placedTable';
import { TABLE_FONTS, tableLook } from '../report/tableStyle';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const MUTED = 'FF7B8794';
const LINE = 'FFD9E2EC';
const LOGO_HEIGHT_PX = 48;
const MAX_COL_WIDTH = 50;
/** 5c-4: chart width on its tab: about a landscape page's (10 in). */
const CHART_WIDTH_PX = 960;
/** Chart height per point of the PDF's: S 160 pt → 296 px, M → 407, L → 555 (the PDF's proportions at 10 in wide). */
const CHART_PX_PER_PT = 1.85;
const ROW_PX = 20; // Excel's default row height (15 pt)
const MIN_XLSX_CHART_PX = 170; // native charts on a placed page are at least this tall
const PANEL_GAP_PX = 20; // 5c-5: between two panels side by side
const PAGE_PX = 640; // 5c-5: printable height of a landscape A4 page at 100 % (6.8 in, a little less for safety)
/** Above this many labelled points Excel's value labels (which can't hide overlaps) are left out. */
const MAX_LABELLED_POINTS = 60;

/**
 * One tab per Tableau sheet: title block, filters, parameters, then the data table. 5c-4: a sheet
 * with a chart also gets a chart tab (before the table's for "above", after it for "below"; the
 * only tab for "chart only") with a native Excel chart over the numbers it draws.
 */
export async function buildWorkbook(ctx: ReportContext, sheets: SheetData[]): Promise<Uint8Array<ArrayBuffer>> {
  // Native Excel charts (editable, reading the Chart data cells); one that can't be written
  // natively goes in as a picture of the same chart instead (src/export/chartImage.ts)
  await preparePictures(sheets); // "Tableau visual from the sheet" pictures
  const models = sheets.flatMap((s) => (s.chart?.model ? [s.chart.model] : []));
  return withChartImageFallback(
    models,
    (m) => ({ width: CHART_WIDTH_PX, plotHeight: Math.round(m.height * CHART_PX_PER_PT) }),
    (images, failed) => buildWorkbookOnce(ctx, sheets, images, failed),
  );
}

async function buildWorkbookOnce(ctx: ReportContext, sheets: SheetData[], images: ChartImages, failed: Set<ChartModel>): Promise<Uint8Array<ArrayBuffer>> {
  // Loaded on demand: ExcelJS is ~1 MB and only needed when someone exports.
  const { default: ExcelJS } = await import('exceljs');
  const wb: Workbook = new ExcelJS.Workbook();
  wb.creator = 'PixelPrint';
  wb.created = ctx.generatedAt;
  wb.title = ctx.title;
  wb.subject = ctx.filters.filter((f) => !f.isAll).map((f) => `${f.field}: ${f.description}`).join(' | ') || 'No filters';
  wb.description = fingerprint(ctx, sheets.map((s) => ({ sheet: s.sheet, rows: s.rows.length })));

  const logo = ctx.logo ? await placeLogo(wb, ctx.logo) : undefined;
  const usedNames = new Set<string>();
  // 5d: the Cover tab is created first so it is the first tab; it is filled in at the end,
  // once the other tabs (and the rows of their groups) exist.
  const coverWs = ctx.coverPage || ctx.contents ? wb.addWorksheet(tabName('Cover', usedNames)) : undefined;
  const tabs: Array<{ name: string; title: string; bands: Array<{ label: string; row: number }> }> = [];
  const jobs: ChartJob[] = [];
  const treemapJobs: TreemapJob[] = [];
  const plainJobs: PlainChartJob[] = [];
  for (const data of sheets) {
    const title = data.displayName ?? data.sheet;
    const chart = data.chart;
    const model = chart?.model;
    // a chart that couldn't be built leaves the table in place, with a note (as in the PDF)
    const cross = !model ? chart?.table : undefined;
    if (chart && cross) {
      // "Tableau visual from the sheet": a text / highlight table, in cells on a tab of its own
      const tableName = chart.placement === 'only' ? undefined : tabName(title, usedNames);
      const crossName = tableName ? chartTabName(title, usedNames) : tabName(title, usedNames);
      const addCross = () => {
        addCrossTab(wb.addWorksheet(crossName), ctx, data, cross, tableName, logo);
        tabs.push({ name: crossName, title: tableName ? `${title} (chart)` : title, bands: [] });
      };
      const addTableTab = () => tabs.push({ name: tableName!, title, bands: addSheetTab(wb.addWorksheet(tableName!), ctx, data, logo, undefined) });
      if (chart.placement === 'below') {
        addTableTab();
        addCross();
      } else {
        addCross();
        if (tableName) addTableTab();
      }
      continue;
    }
    const picture = !model && chart?.picture?.png ? chart.picture : undefined;
    if (chart && picture) {
      // "Tableau visual from the sheet": Tableau's drawing on a chart tab of its own, as a picture
      const tableName = chart.placement === 'only' ? undefined : tabName(title, usedNames);
      const chartName = tableName ? chartTabName(title, usedNames) : tabName(title, usedNames);
      const addPicture = () => {
        const tm = addPictureTab(wb, wb.addWorksheet(chartName), ctx, data, picture, tableName, logo);
        if (tm && 'treemap' in tm) treemapJobs.push(tm);
        else if (tm) plainJobs.push(tm);
        tabs.push({ name: chartName, title: tableName ? `${title} (chart)` : title, bands: [] });
      };
      const addTableTab = () => tabs.push({ name: tableName!, title, bands: addSheetTab(wb.addWorksheet(tableName!), ctx, data, logo, undefined) });
      if (chart.placement === 'below') {
        addTableTab();
        addPicture();
      } else {
        addPicture();
        if (tableName) addTableTab();
      }
      continue;
    }
    const problem = chart && !model ? `Chart not drawn: ${chart.problem ?? 'it could not be built'}` : undefined;
    // names first, so the table keeps the sheet's own name whichever tab comes first
    const tableName = chart?.placement === 'only' && model ? undefined : tabName(title, usedNames);
    const addTable = () => tabs.push({ name: tableName!, title, bands: addSheetTab(wb.addWorksheet(tableName!), ctx, data, logo, problem) });
    if (!chart || !model) {
      addTable();
      continue;
    }
    const chartName = tableName ? chartTabName(title, usedNames) : tabName(title, usedNames);
    const addChart = () => {
      const png = images.get(model);
      const tabJobs = addChartTab(wb, wb.addWorksheet(chartName), ctx, data, model, tableName, logo, png);
      // a chart part that can't be built is drawn again as a picture (this build is thrown away)
      try {
        tabJobs.forEach((j) => chartXml(j));
      } catch (err) {
        console.warn(`[PixelPrint] Excel chart "${model.title}": ${err instanceof Error ? err.message : String(err)}`);
        failed.add(model);
      }
      jobs.push(...tabJobs);
      tabs.push({ name: chartName, title: tableName ? `${title} (chart)` : title, bands: [] });
    };
    if (chart.placement === 'below') {
      addTable();
      addChart();
    } else {
      addChart();
      if (tableName) addTable();
    }
  }
  if (coverWs) fillCover(coverWs, ctx, tabs, logo);

  // In the browser ExcelJS returns a Uint8Array (typed as Node's Buffer); copy into a
  // plain ArrayBuffer-backed array so it is a valid Blob part.
  const file = Uint8Array.from(new Uint8Array(await wb.xlsx.writeBuffer()));
  // 5c-4: ExcelJS can't write charts; they're added to the file it wrote
  return jobs.length > 0 || treemapJobs.length > 0 || plainJobs.length > 0 ? injectCharts(file, jobs, treemapJobs, plainJobs) : file;
}

/**
 * 5c-4: a chart tab: the sheet's title block and filters, the chart's title and caption, a
 * native Excel chart, its notes, then "Chart data": the numbers the chart draws, one column per
 * series (the chart's series point at these cells, so a changed number changes the chart).
 * 5c-5 small multiples: one line of legend, then a chart per panel, two per row, each titled
 * with its value; Chart data has a column per panel and series ("AUD · Balance").
 */
function addChartTab(wb: Workbook, ws: Worksheet, ctx: ReportContext, data: SheetData, m: ChartModel, tableTab: string | undefined, logo?: PlacedLogo, png?: ChartPng): ChartJob[] {
  const brand = argb(ctx.brandColor);
  const ink = argb(brandTextColor(ctx.brandColor));
  const theme = themeOf(ctx.theme);
  const n = m.categories.length;
  // days, weeks and months stay dates in the cells; quarters ("Q1 2026"), years and categories are text
  const dated = typeof m.categories[0] === 'number' && m.grain !== 'quarter' && m.grain !== 'year';
  const xFormat = dated ? (m.grain === 'month' ? 'mmm yyyy' : 'dd-mmm-yy') : undefined;
  // the charts drawn: the chart itself, or one per panel; Chart data has a column per series of each
  const panels = m.panels ? panelModels(m) : undefined;
  const charts = panels ?? [m];
  const dataCols = charts.flatMap((p) => p.series.map((s) => ({ s, header: panels ? `${p.title} · ${s.name}` : s.name })));
  const formatOf = (s: ChartModel['series'][number]) => {
    const f = withNegativeStyle(numberStyleFormat(s.style), m.negatives);
    return ctx.zeroDash ? withZeroDash(f) : f; // 6f
  };
  const valueFormats = dataCols.map((d) => formatOf(d.s));

  // column A holds the x values and the filters' field names; one column per series after it
  const longestX = Math.max(m.xTitle.length, ...m.categoryLabels.slice(0, 500).map((l) => l.length));
  ws.getColumn(1).width = Math.min(40, Math.max(14, longestX + 2));
  dataCols.forEach((d, i) => (ws.getColumn(i + 2).width = Math.min(30, Math.max(14, d.header.length + 2))));
  ws.views = [{ showGridLines: false }];

  // --- logo + title block, filters and parameters: as on the table's tab ---
  if (logo) {
    const logoRow = ws.addRow([]);
    logoRow.height = (logo.height * 72) / 96 + 4;
    ws.addImage(logo.id, { tl: { col: 0, row: logoRow.number - 1 }, ext: { width: logo.width, height: logo.height } });
  }
  ws.addRow([ctx.title]).font = { bold: true, size: 14, color: { argb: ink } };
  if (ctx.subtitle) ws.addRow([ctx.subtitle]).font = { size: 10, color: { argb: MUTED } };
  ws.addRow([data.displayName ?? data.sheet]).font = { bold: true, size: 11 };
  ws.addRow([`Generated ${formatGenerated(ctx)} · chart of ${data.rows.length.toLocaleString(REPORT_LOCALE)} rows · PixelPrint`]).font = { size: 9, color: { argb: MUTED } };
  ws.addRow([]);
  addKeyValueBlock(
    ws,
    'Filters applied',
    filtersForSheet(ctx, data.sheet).map((f) => [f.field.replace(/^\.+/, ''), f.description, f.isAll]),
    NO_FILTERS_TEXT,
    ink,
  );
  if (ctx.parameters.length > 0) addKeyValueBlock(ws, 'Parameters', ctx.parameters.map((p) => [p.name, p.value, false]), '', ink);

  // --- the chart: title, caption, then blank rows it floats over, then its notes ---
  ws.addRow([m.title]).font = { bold: true, size: 12, color: { argb: 'FF1F2933' } };
  if (m.caption) ws.addRow([m.caption]).font = { size: 9, color: { argb: MUTED } };
  // 5c-5: panels share one line of legend (Excel can't share a legend between charts)
  const names = new Map<string, string>();
  for (const s of m.series) if (!names.has(s.split ?? s.name)) names.set(s.split ?? s.name, s.color);
  if (panels && !png && m.legend && names.size > 1) {
    ws.addRow([]).getCell(1).value = {
      richText: [...names].flatMap(([name, color], i) => [
        { text: '■ ', font: { size: 10, color: { argb: argb(color) } } },
        { text: name + (i < names.size - 1 ? '     ' : ''), font: { size: 10, color: { argb: 'FF1F2933' } } },
      ]),
    };
  }
  // where each chart goes: the chart under the caption, or panels two per row
  const height = Math.round(m.height * CHART_PX_PER_PT);
  const across = panels && panels.length > 1 ? 2 : 1;
  const width = across === 2 ? Math.floor((CHART_WIDTH_PX - PANEL_GAP_PX) / 2) : CHART_WIDTH_PX;
  const places: Array<{ row: number; col: number; colOff: number }> = [];
  const blockRows = Math.ceil(height / ROW_PX) + 1;
  let pageTop = 1; // first row of the printed page being filled
  if (png) {
    // the native chart couldn't be written: the same chart (panels and legend included) as a picture
    const k = CHART_WIDTH_PX / png.width;
    const ext = { width: CHART_WIDTH_PX, height: Math.round(png.height * k) };
    const id = wb.addImage({ base64: png.base64, extension: 'png' });
    ws.addImage(id, { tl: { col: 0, row: ws.rowCount }, ext });
    for (let r = 0; r < Math.ceil(ext.height / ROW_PX) + 1; r++) ws.addRow([]);
  }
  for (let k = 0; !png && k < charts.length; k += across) {
    // 5c-5: a row of panels that doesn't fit on the page starts a new one (never a chart in two halves)
    if (panels && k > 0 && rowsPx(ws, pageTop, ws.rowCount) + blockRows * ROW_PX > PAGE_PX) {
      ws.getRow(ws.rowCount).addPageBreak();
      pageTop = ws.rowCount + 1;
    }
    const row = ws.rowCount; // the next row, 0-based
    for (let j = 0; j < across && k + j < charts.length; j++) places.push({ row, ...columnAt(ws, j * (width + PANEL_GAP_PX)) });
    for (let r = 0; r < blockRows; r++) ws.addRow([]);
  }
  const most = Math.max(...charts.map((p) => n * p.series.length));
  const labelled = m.labels && most <= MAX_LABELLED_POINTS;
  const points = most.toLocaleString(REPORT_LOCALE);
  const notes = [
    ...m.notes,
    ...(m.labels && !labelled && !png ? [`Value labels left out: ${points} points${panels ? ' per chart' : ''} are too many to label (Excel can't hide the ones that overlap)`] : []),
    ...(png ? ['This chart is a picture: it could not be written as an editable Excel chart. Its numbers are under Chart data.'] : []),
  ];
  for (const note of notes) ws.addRow([note]).font = { italic: true, size: 9, color: { argb: MUTED } };
  const chartEnd = ws.rowCount; // last row of the chart part (title block, chart, notes)
  ws.addRow([]);

  // Printing this tab gives ONE page: the chart part (title block, filters, chart, notes), scaled
  // to fit. Printing the whole tab "fit to width" went wrong both ways in the 5c-4 tests: a wide
  // Chart data table (27 series) shrank everything to a tiny size, and a Large chart under the
  // title block ran past the bottom of the page. The numbers stay on the tab for editing; every
  // row prints from the table's tab.
  const chartCols = columnsUnder(ws, CHART_WIDTH_PX);

  // --- Chart data: what the chart draws ---
  ws.addRow(['Chart data']).font = { bold: true, color: { argb: ink } };
  const where = tableTab ? ` Every row of the sheet is on the "${tableTab}" tab.` : '';
  const reads = png ? 'The numbers the chart shows.' : 'The chart reads these cells: change a number and the chart follows.';
  ws.addRow([`${reads} Printing this tab gives the chart on one page, without these cells.${where}`]).font = { size: 9, color: { argb: MUTED } };
  const header = ws.addRow([m.xTitle, ...dataCols.map((d) => d.header)]);
  header.eachCell((cell, col) => {
    if (theme.headerFill) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: brand } };
      cell.font = { bold: true, color: { argb: argb(contrastText(ctx.brandColor)) } };
    } else {
      cell.font = { bold: true, color: { argb: ink } };
      cell.border = { bottom: { style: 'medium', color: { argb: brand } } };
    }
    cell.alignment = { vertical: 'middle', wrapText: true, horizontal: col === 1 ? 'left' : 'right' };
  });
  m.categories.forEach((c, k) => {
    const row = ws.addRow([dated ? new Date(c as number) : m.categoryLabels[k], ...dataCols.map((d) => d.s.values[k])]);
    for (let i = 0; i <= dataCols.length; i++) {
      const cell = row.getCell(i + 1);
      if (i === 0) {
        cell.alignment = { horizontal: 'left' };
        if (xFormat) cell.numFmt = xFormat;
      } else cell.numFmt = valueFormats[i - 1];
      cell.border = { bottom: { style: 'hair', color: { argb: LINE } } };
    }
  });

  ws.pageSetup = {
    orientation: 'landscape',
    paperSize: 9, // A4
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: panels && !png ? 0 : 1, // one page: the chart part (panels: as many pages as their rows need)
    margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
    printArea: `A1:${colLetter(chartCols)}${chartEnd}`,
  };
  ws.headerFooter = {
    oddHeader: `&L&8${escapeHeader(ctx.title)}&R&8${escapeHeader(data.displayName ?? data.sheet)}`,
    oddFooter: `&L&8${escapeHeader([ctx.footerText.trim(), 'PixelPrint'].filter(Boolean).join(' · '))}&R&8Page &P of &N`,
  };
  if (png) return []; // a picture: no chart part to add
  const scales = panels && !m.panelOwnScale ? panelScales(m, 4) : undefined;
  let next = 0; // the chart's first column in Chart data, after column A
  return charts.map((p, k) => {
    const first = next;
    next += p.series.length;
    return {
      sheetId: ws.id,
      tab: ws.name,
      model: p,
      labelled,
      at: places[k],
      width,
      height,
      headerRow: header.number,
      firstRow: header.number + 1,
      lastRow: header.number + n,
      xCol: 1,
      xFormat,
      seriesCols: p.series.map((_, i) => first + i + 2),
      valueFormats: valueFormats.slice(first, first + p.series.length),
      ...(panels ? { title: p.title, legend: false, ...(scales ? { scales } : {}) } : {}),
    };
  });
}

/**
 * "Tableau visual from the sheet": a text or highlight table in cells (real numbers, formatted as
 * Tableau writes them; highlight colours as cell fills), under the title block.
 */
function addCrossTab(ws: Worksheet, ctx: ReportContext, data: SheetData, t: CrossTable, tableTab: string | undefined, logo?: PlacedLogo): void {
  const ink = argb(brandTextColor(ctx.brandColor));
  ws.views = [{ showGridLines: false }];
  if (logo) {
    const logoRow = ws.addRow([]);
    logoRow.height = (logo.height * 72) / 96 + 4;
    ws.addImage(logo.id, { tl: { col: 0, row: logoRow.number - 1 }, ext: { width: logo.width, height: logo.height } });
  }
  ws.addRow([ctx.title]).font = { bold: true, size: 14, color: { argb: ink } };
  if (ctx.subtitle) ws.addRow([ctx.subtitle]).font = { size: 10, color: { argb: MUTED } };
  ws.addRow([data.displayName ?? data.sheet]).font = { bold: true, size: 11 };
  ws.addRow([`Generated ${formatGenerated(ctx)} · ${data.rows.length.toLocaleString(REPORT_LOCALE)} rows · PixelPrint`]).font = { size: 9, color: { argb: MUTED } };
  ws.addRow([]);
  addKeyValueBlock(ws, 'Filters applied', filtersForSheet(ctx, data.sheet).map((f) => [f.field.replace(/^\.+/, ''), f.description, f.isAll]), NO_FILTERS_TEXT, ink);
  if (ctx.parameters.length > 0) addKeyValueBlock(ws, 'Parameters', ctx.parameters.map((p) => [p.name, p.value, false]), '', ink);
  ws.addRow([t.title]).font = { bold: true, size: 12, color: { argb: 'FF1F2933' } };
  const nRow = Math.max(1, t.rowFields.length);
  // the cells' number format, from how Tableau writes them (1,234 · $1,234.50 · 12.5%)
  const texts = t.rows.flatMap((r) => r.cells.filter((c) => c && c.value !== null).map((c) => c!.text));
  const numFmt = withNegativeStyle(numberStyleFormat(inferNumberStyle(texts.slice(0, 500), texts.every((x) => !/[.]\d/.test(x)))), ctx.negatives);
  const rule = { bottom: { style: 'thin' as const, color: { argb: 'FFCBD2D9' } } };
  if (t.colField) {
    const r = ws.addRow([...Array(nRow).fill(''), t.colField]);
    ws.mergeCells(r.number, nRow + 1, r.number, nRow + t.colKeys.length);
    r.getCell(nRow + 1).alignment = { horizontal: 'center' };
  }
  const header = ws.addRow([...[...Array(nRow).keys()].map((i) => t.rowFields[i] ?? ''), ...t.colKeys]);
  header.eachCell((c, i) => {
    c.border = rule;
    c.alignment = { horizontal: i <= nRow ? 'left' : 'right', wrapText: true };
  });
  t.rows.forEach((r, ri) => {
    const row = ws.addRow([...[...Array(nRow).keys()].map((i) => r.keys[i] ?? ''), ...r.cells.map((c) => (c ? (c.value ?? c.text) : null))]);
    for (let j = 0; j < nRow + t.colKeys.length; j++) {
      const cell = row.getCell(j + 1);
      const c = j >= nRow ? r.cells[j - nRow] : undefined;
      cell.border = { bottom: { style: 'hair', color: { argb: LINE } } };
      if (j >= nRow && c?.value !== null && c) cell.numFmt = numFmt;
      if (c?.fill) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(c.fill) } };
        cell.font = { color: { argb: argb(c.ink ?? '#1F2933') } };
      } else if (!t.highlight && ri % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF5F7FA' } };
    }
  });
  for (const n of t.notes) ws.addRow([n]).font = { italic: true, size: 9, color: { argb: MUTED } };
  if (tableTab) ws.addRow([`Every row of the sheet is on the "${tableTab}" tab.`]).font = { size: 9, color: { argb: MUTED } };
  // widths by content
  for (let j = 1; j <= nRow + t.colKeys.length; j++) {
    const texts = j <= nRow ? [t.rowFields[j - 1] ?? '', ...t.rows.map((r) => r.keys[j - 1] ?? '')] : [t.colKeys[j - nRow - 1], ...t.rows.map((r) => r.cells[j - nRow - 1]?.text ?? '')];
    ws.getColumn(j).width = Math.min(40, Math.max(10, ...texts.map((x) => x.length + 2)));
  }
  ws.getColumn(1).width = Math.max(ws.getColumn(1).width ?? 10, 18);
  ws.pageSetup = { orientation: 'landscape', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } };
  ws.headerFooter = {
    oddHeader: `&L&8${escapeHeader(ctx.title)}&R&8${escapeHeader(data.displayName ?? data.sheet)}`,
    oddFooter: `&L&8${escapeHeader([ctx.footerText.trim(), 'PixelPrint'].filter(Boolean).join(' · '))}&R&8Page &P of &N`,
  };
}

/**
 * "Tableau visual from the sheet": a chart tab with the title block and Tableau's drawing, as a
 * picture. A treemap instead gets Excel's own Treemap chart (added to the file afterwards, see
 * the job returned) over its numbers, written under "Chart data".
 */
function addPictureTab(wb: Workbook, ws: Worksheet, ctx: ReportContext, data: SheetData, pic: ChartPicture, tableTab: string | undefined, logo?: PlacedLogo): TreemapJob | PlainChartJob | undefined {
  const ink = argb(brandTextColor(ctx.brandColor));
  ws.views = [{ showGridLines: false }];
  ws.getColumn(1).width = 18;
  if (logo) {
    const logoRow = ws.addRow([]);
    logoRow.height = (logo.height * 72) / 96 + 4;
    ws.addImage(logo.id, { tl: { col: 0, row: logoRow.number - 1 }, ext: { width: logo.width, height: logo.height } });
  }
  ws.addRow([ctx.title]).font = { bold: true, size: 14, color: { argb: ink } };
  if (ctx.subtitle) ws.addRow([ctx.subtitle]).font = { size: 10, color: { argb: MUTED } };
  ws.addRow([data.displayName ?? data.sheet]).font = { bold: true, size: 11 };
  ws.addRow([`Generated ${formatGenerated(ctx)} · chart of ${data.rows.length.toLocaleString(REPORT_LOCALE)} rows · PixelPrint`]).font = { size: 9, color: { argb: MUTED } };
  ws.addRow([]);
  addKeyValueBlock(ws, 'Filters applied', filtersForSheet(ctx, data.sheet).map((f) => [f.field.replace(/^\.+/, ''), f.description, f.isAll]), NO_FILTERS_TEXT, ink);
  if (ctx.parameters.length > 0) addKeyValueBlock(ws, 'Parameters', ctx.parameters.map((p) => [p.name, p.value, false]), '', ink);
  ws.addRow([pic.title]).font = { bold: true, size: 12, color: { argb: 'FF1F2933' } };
  const png = pic.png!;
  const ext = { width: CHART_WIDTH_PX, height: Math.round(png.height * (CHART_WIDTH_PX / png.width)) };
  const chartRow = ws.rowCount; // 0-based: the row under the chart's title
  const native = !!(pic.treemap || pic.pie || pic.scatter);
  if (!native) ws.addImage(wb.addImage({ base64: png.base64, extension: 'png' }), { tl: { col: 0, row: chartRow }, ext });
  for (let r = 0; r < Math.ceil(ext.height / ROW_PX) + 1; r++) ws.addRow([]);
  for (const n of pic.notes) ws.addRow([n]).font = { italic: true, size: 9, color: { argb: MUTED } };
  if (tableTab) ws.addRow([`Every row of the sheet is on the "${tableTab}" tab.`]).font = { size: 9, color: { argb: MUTED } };
  let job: TreemapJob | PlainChartJob | undefined;
  const printRows = ws.rowCount;
  if (pic.treemap) {
    // the treemap's numbers: Excel's chart reads these cells (change one, the chart follows)
    const t = pic.treemap;
    ws.addRow([]);
    ws.addRow(['Chart data']).font = { bold: true, size: 10, color: { argb: ink } };
    const head = ws.addRow([...t.levels, t.measure]);
    head.font = { bold: true, size: 10 };
    head.eachCell((c) => (c.border = { bottom: { style: 'thin', color: { argb: LINE } } }));
    for (const r of t.rows) ws.addRow([...r.path, r.value]).getCell(t.levels.length + 1).numFmt = t.numberFormat;
    t.levels.forEach((_, i) => (ws.getColumn(i + 1).width = Math.max(ws.getColumn(i + 1).width ?? 10, 18)));
    ws.getColumn(t.levels.length + 1).width = Math.max(ws.getColumn(t.levels.length + 1).width ?? 10, 14);
    job = { sheetId: ws.id, tab: ws.name, treemap: t, at: { row: chartRow, col: 0 }, width: ext.width, height: ext.height, headerRow: head.number, firstCol: 1 };
  } else if (pic.pie || pic.scatter) {
    // a pie / a scatter plot: Excel's own chart over these cells (change one, the chart follows)
    ws.addRow([]);
    ws.addRow(['Chart data']).font = { bold: true, size: 10, color: { argb: ink } };
    const headerCells = pic.pie ? [pic.pie.colorBy, pic.pie.measure] : [...(pic.scatter!.colorBy ? [pic.scatter!.colorBy] : []), pic.scatter!.xTitle, pic.scatter!.yTitle];
    const head = ws.addRow(headerCells);
    head.font = { bold: true, size: 10 };
    head.eachCell((c) => (c.border = { bottom: { style: 'thin', color: { argb: LINE } } }));
    let xml: string;
    if (pic.pie) {
      const p = pic.pie;
      for (const s of p.slices) ws.addRow([s.label, s.value]).getCell(2).numFmt = p.numberFormat;
      xml = pieXml(p, ws.name, head.number, 1);
    } else {
      const s = pic.scatter!;
      const xCol = s.colorBy ? 2 : 1;
      const firstRows: number[] = [];
      for (const g of s.groups) {
        firstRows.push(ws.rowCount + 1);
        for (const p of g.points) {
          const row = ws.addRow([...(s.colorBy ? [g.name] : []), p.x, p.y]);
          row.getCell(xCol).numFmt = s.xFormat;
          row.getCell(xCol + 1).numFmt = s.yFormat;
        }
      }
      xml = scatterXml(s, ws.name, head.number, xCol, firstRows, s.colorBy ? 1 : undefined);
    }
    headerCells.forEach((_, i) => (ws.getColumn(i + 1).width = Math.max(ws.getColumn(i + 1).width ?? 10, 16)));
    job = { sheetId: ws.id, tab: ws.name, xml, title: pic.title, at: { row: chartRow, col: 0 }, width: ext.width, height: ext.height };
  }
  ws.pageSetup = {
    orientation: 'landscape',
    paperSize: 9, // A4
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 1,
    margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
    printArea: `A1:${colLetter(columnsUnder(ws, CHART_WIDTH_PX))}${printRows}`,
  };
  ws.headerFooter = {
    oddHeader: `&L&8${escapeHeader(ctx.title)}&R&8${escapeHeader(data.displayName ?? data.sheet)}`,
    oddFooter: `&L&8${escapeHeader([ctx.footerText.trim(), 'PixelPrint'].filter(Boolean).join(' · '))}&R&8Page &P of &N`,
  };
  return job;
}

// ---------- the report builder's pages: one tab per page, every visual at its place ----------

/**
 * The builder's layout in Excel: a tab per report page (the page's width in 12 grid columns),
 * each visual anchored where it is on the page: native Excel charts reading their numbers from a
 * hidden "Chart data" tab, Tableau's pictures, and tables with every row (a table longer than its
 * box pushes what is under it down). Small multiples go in as a picture of the chart.
 */
export async function buildWorkbookPlaced(ctx: ReportContext, plan: PlacedPlan): Promise<Uint8Array<ArrayBuffer>> {
  const sheets = plan.pages.flatMap((p) => p.items.map((i) => i.data));
  await preparePictures(sheets);
  const charts = placedCharts(plan);
  const px = (pt: number) => Math.round((pt * 96) / 72);
  const sizes = new Map(charts.map(({ model, item }) => [model, { width: px(item.box.width), plotHeight: Math.max(120, px(item.box.height) - 90) }] as const));
  let first = true;
  return withChartImageFallback(
    charts.map((c) => c.model),
    (m) => sizes.get(m) ?? { width: 600, plotHeight: 300 },
    (images, failed) => {
      // small multiples: one picture of all the panels (a grid of native charts doesn't fit a box)
      if (first) {
        first = false;
        const panels = charts.filter((c) => c.model.panels).map((c) => c.model);
        if (panels.length) {
          panels.forEach((m) => failed.add(m));
          return Promise.resolve(new Uint8Array(0) as Uint8Array<ArrayBuffer>);
        }
      }
      return buildWorkbookPlacedOnce(ctx, plan, images, failed);
    },
  );
}

async function buildWorkbookPlacedOnce(ctx: ReportContext, plan: PlacedPlan, images: ChartImages, failed: Set<ChartModel>): Promise<Uint8Array<ArrayBuffer>> {
  const { default: ExcelJS } = await import('exceljs');
  const wb: Workbook = new ExcelJS.Workbook();
  wb.creator = 'PixelPrint';
  wb.created = ctx.generatedAt;
  wb.title = ctx.title;
  wb.subject = ctx.filters.filter((f) => !f.isAll).map((f) => `${f.field}: ${f.description}`).join(' | ') || 'No filters';
  const logo = ctx.logo ? await placeLogo(wb, ctx.logo) : undefined;
  const used = new Set<string>();
  // the Cover tab carries the cover and the contents (a link to each page tab)
  const coverWs = ctx.coverPage || ctx.contents ? wb.addWorksheet(tabName('Cover', used)) : undefined;
  const ink = argb(brandTextColor(ctx.brandColor));
  const g = plan.geometry;
  const px = (pt: number) => Math.round((pt * 96) / 72);
  const colPx = px(g.usable.width) / 12;
  const TOP_ROWS = 2; // the report's title, then a blank row

  // the report's pages; the continuation pages are for paged formats (Excel has every row)
  const pages = plan.pages.filter((p) => p.items.some((it) => !it.continued));
  const tabsMade = pages.map((_, i) => wb.addWorksheet(tabName(`Page ${i + 1}`, used)));
  const dataWs = wb.addWorksheet(tabName('Chart data', used));
  dataWs.state = 'hidden';
  dataWs.getColumn(1).width = 24;
  const jobs: ChartJob[] = [];
  const treemapJobs: TreemapJob[] = [];
  const plainJobs: PlainChartJob[] = [];
  const tabs: Array<{ name: string; title: string; bands: Array<{ label: string; row: number }> }> = [];

  pages.forEach((page, pi) => {
    const ws = tabsMade[pi];
    tabs.push({ name: ws.name, title: `Page ${pi + 1}`, bands: [] });
    ws.views = [{ showGridLines: false }];
    for (let c = 1; c <= 12; c++) ws.getColumn(c).width = Math.max(4, (colPx - 5) / 7);
    ws.getCell(1, 1).value = ctx.title;
    ws.getCell(1, 1).font = { bold: true, size: 14, color: { argb: ink } };
    // visuals top to bottom; a table longer than its box pushes down what is under it
    const done: Array<{ left: number; right: number; bottom: number }> = [];
    const items = page.items.filter((it) => !it.continued).sort((a, b) => a.box.y - b.box.y || a.box.x - b.box.x);
    for (const it of items) {
      const left = px(it.box.x - g.usable.x);
      const right = left + px(it.box.width);
      let top = px(it.box.y - g.usable.y);
      for (const d of done) if (d.left < right && left < d.right && d.bottom > top) top = d.bottom + 8;
      const row0 = TOP_ROWS + Math.round(top / ROW_PX); // 0-based row of the heading
      const col0 = Math.min(11, Math.max(0, Math.round(left / colPx))); // 0-based
      if (it.kind === 'text') {
        // a text box: one merged cell over its box, the words as rich text
        const rows = Math.max(1, Math.round(px(it.box.height) / ROW_PX));
        const cols = Math.max(1, Math.min(12 - col0, Math.round(px(it.box.width) / colPx)));
        placedXlsxText(ws, it.text!, row0 + 1, col0 + 1, rows, cols);
        done.push({ left, right, bottom: (row0 - TOP_ROWS + rows) * ROW_PX });
        continue;
      }
      ws.getCell(row0 + 1, col0 + 1).value = it.title;
      ws.getCell(row0 + 1, col0 + 1).font = { bold: true, size: 10, color: { argb: ink } };
      const area = { row: row0 + 1, col: col0, width: px(it.box.width), height: Math.max(60, px(it.box.height) - ROW_PX - 4) };
      const used = placedXlsxItem(wb, ws, dataWs, ctx, it, area, images, failed, jobs, treemapJobs, plainJobs);
      done.push({ left, right, bottom: (area.row - TOP_ROWS) * ROW_PX + used });
    }
    ws.pageSetup = {
      orientation: g.landscape ? 'landscape' : 'portrait',
      paperSize: paperOf(g),
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
    };
    ws.headerFooter = {
      oddHeader: `&L&8${escapeHeader(ctx.title)}&R&8Page ${pi + 1}`,
      oddFooter: `&L&8${escapeHeader([ctx.footerText.trim(), 'PixelPrint'].filter(Boolean).join(' · '))}&R&8Page &P of &N`,
    };
  });
  if (coverWs) fillCover(coverWs, ctx, tabs, logo);
  wb.description = fingerprint(ctx, sheetsOf(plan).map((s) => ({ sheet: s.sheet, rows: s.rows.length })));

  const file = Uint8Array.from(new Uint8Array(await wb.xlsx.writeBuffer()));
  return jobs.length > 0 || treemapJobs.length > 0 || plainJobs.length > 0 ? injectCharts(file, jobs, treemapJobs, plainJobs) : file;
}

const sheetsOf = (plan: PlacedPlan) => plan.pages.flatMap((p) => p.items.filter((it) => !it.continued).map((it) => it.full ?? it.data));

/**
 * One visual at its place: `area.row` (0-based) is the row under its heading, `area.col` its first
 * column. Returns how far down it reaches (px from the page's first grid row).
 */
function placedXlsxItem(
  wb: Workbook,
  ws: Worksheet,
  dataWs: Worksheet,
  ctx: ReportContext,
  it: PlacedItem,
  area: { row: number; col: number; width: number; height: number },
  images: ChartImages,
  failed: Set<ChartModel>,
  jobs: ChartJob[],
  treemapJobs: TreemapJob[],
  plainJobs: PlainChartJob[],
): number {
  const reach = (rows: number) => (area.row - 2 + rows) * ROW_PX;
  // a picture fits the block as it is (the minimum height below is for Excel's own charts only)
  const box = area;
  const picture = (png: { base64: string; width: number; height: number }) => {
    const k = Math.min(box.width / png.width, box.height / png.height);
    const ext = { width: Math.round(png.width * k), height: Math.round(png.height * k) };
    ws.addImage(wb.addImage({ base64: png.base64, extension: 'png' }), { tl: { col: box.col, row: box.row }, ext });
    return reach(Math.ceil(ext.height / ROW_PX));
  };
  if (it.kind === 'note') {
    ws.getCell(area.row + 1, area.col + 1).value = it.note ?? '';
    ws.getCell(area.row + 1, area.col + 1).font = { italic: true, size: 9, color: { argb: MUTED } };
    return reach(1);
  }
  if (it.kind === 'table') return reach(placedXlsxTable(ws, ctx, it.full ?? it.data, it.grid ?? tableGrid(it.full ?? it.data, ctx), area.row + 1, area.col + 1) + 1);
  const chart = it.data.chart!;
  if (!chart.model && chart.table) return reach(placedXlsxCross(ws, chart.table, area.row + 1, area.col + 1) + 1);
  // Excel's own charts (native, treemap, pie, scatter) shorter than this can't show their axis labels: they get
  // this much, and what's under them moves down (pictures keep the block's size: see picture above)
  if (area.height < MIN_XLSX_CHART_PX) area = { ...area, height: MIN_XLSX_CHART_PX };
  const rows = Math.ceil(area.height / ROW_PX);
  if (!chart.model && chart.picture?.png) {
    const pic = chart.picture;
    if (pic.treemap) {
      const t = pic.treemap;
      const head = dataWs.addRow([...t.levels, t.measure]);
      head.font = { bold: true };
      for (const r of t.rows) dataWs.addRow([...r.path, r.value]).getCell(t.levels.length + 1).numFmt = t.numberFormat;
      dataWs.addRow([]);
      treemapJobs.push({ sheetId: ws.id, tab: dataWs.name, treemap: t, at: { row: area.row, col: area.col }, width: area.width, height: area.height, headerRow: head.number, firstCol: 1 });
      return reach(rows);
    }
    if (pic.pie || pic.scatter) {
      const headerCells = pic.pie ? [pic.pie.colorBy, pic.pie.measure] : [...(pic.scatter!.colorBy ? [pic.scatter!.colorBy] : []), pic.scatter!.xTitle, pic.scatter!.yTitle];
      const head = dataWs.addRow(headerCells);
      head.font = { bold: true };
      let xml: string;
      if (pic.pie) {
        for (const sl of pic.pie.slices) dataWs.addRow([sl.label, sl.value]).getCell(2).numFmt = pic.pie.numberFormat;
        xml = pieXml(pic.pie, dataWs.name, head.number, 1);
      } else {
        const sc = pic.scatter!;
        const xCol = sc.colorBy ? 2 : 1;
        const firstRows: number[] = [];
        for (const grp of sc.groups) {
          firstRows.push(dataWs.rowCount + 1);
          for (const pt of grp.points) dataWs.addRow([...(sc.colorBy ? [grp.name] : []), pt.x, pt.y]);
        }
        xml = scatterXml(sc, dataWs.name, head.number, xCol, firstRows, sc.colorBy ? 1 : undefined);
      }
      dataWs.addRow([]);
      plainJobs.push({ sheetId: ws.id, tab: dataWs.name, xml, title: pic.title, at: { row: area.row, col: area.col }, width: area.width, height: area.height });
      return reach(rows);
    }
    return picture(pic.png!);
  }
  const m = chart.model;
  if (!m) {
    ws.getCell(area.row + 1, area.col + 1).value = `Chart not drawn: ${chart.problem ?? 'it could not be built'}`;
    return reach(1);
  }
  const png = images.get(m);
  if (png || m.panels) return png ? picture(png) : reach(rows);
  // the chart's numbers on "Chart data", one column per series; the chart reads those cells
  const dated = typeof m.categories[0] === 'number' && m.grain !== 'quarter' && m.grain !== 'year';
  const xFormat = dated ? (m.grain === 'month' ? 'mmm yyyy' : 'dd-mmm-yy') : undefined;
  const formatOf = (st: ChartModel['series'][number]['style']) => {
    const f = withNegativeStyle(numberStyleFormat(st), m.negatives);
    return ctx.zeroDash ? withZeroDash(f) : f;
  };
  dataWs.addRow([m.title]).font = { bold: true, color: { argb: argb(brandTextColor(ctx.brandColor)) } };
  const header = dataWs.addRow([m.xTitle, ...m.series.map((x) => x.name)]);
  header.font = { bold: true };
  const firstRow = dataWs.rowCount + 1;
  m.categories.forEach((c, k) => {
    const row = dataWs.addRow([dated ? new Date(c as number) : m.categoryLabels[k], ...m.series.map((x) => x.values[k])]);
    if (xFormat) row.getCell(1).numFmt = xFormat;
    m.series.forEach((x, i) => (row.getCell(i + 2).numFmt = formatOf(x.style)));
  });
  const lastRow = dataWs.rowCount;
  dataWs.addRow([]);
  const job: ChartJob = {
    sheetId: ws.id,
    tab: dataWs.name,
    model: m,
    labelled: m.labels && m.categories.length * m.series.length <= MAX_LABELLED_POINTS,
    at: { row: area.row, col: area.col },
    width: area.width,
    height: area.height,
    framed: !!ctx.blockBorders,
    headerRow: header.number,
    firstRow,
    lastRow,
    xCol: 1,
    xFormat,
    seriesCols: m.series.map((_, i) => i + 2),
    valueFormats: m.series.map((x) => formatOf(x.style)),
  };
  try {
    chartXml(job);
    jobs.push(job);
  } catch (err) {
    console.warn(`[PixelPrint] Excel chart "${m.title}": ${err instanceof Error ? err.message : String(err)}`);
    failed.add(m); // drawn again as a picture
  }
  return reach(rows);
}

/** A text box over rows × cols cells from (row, col), 1-based: merged, rich text, wrapped. */
function placedXlsxText(ws: Worksheet, t: NonNullable<PlacedItem['text']>, row: number, col: number, rows: number, cols: number): void {
  if (rows > 1 || cols > 1) ws.mergeCells(row, col, row + rows - 1, col + cols - 1);
  const richText = t.paragraphs.flatMap((p, i) => [
    ...(i > 0 ? [{ text: '\n', font: { size: t.size } }] : []),
    ...(p.bullet ? [{ text: '• ', font: { size: t.size } }] : []),
    ...p.runs.map((r) => ({ text: r.text, font: { size: t.size, ...(r.bold ? { bold: true } : {}), ...(r.italic ? { italic: true } : {}), ...(r.underline ? { underline: true } : {}), ...(r.color ? { color: { argb: argb(r.color) } } : {}) } })),
  ]);
  const cell = ws.getCell(row, col);
  cell.value = { richText };
  cell.alignment = { wrapText: true, vertical: 'top', horizontal: t.paragraphs[0]?.align ?? 'left' };
}

/**
 * A placed table from (row, col), 1-based, all of it: the header, group bands, every row, group
 * and grand totals (or a Form's records), with the report's number formats, rules and colour
 * scales (Excel's own, over the data rows). Returns how many rows it takes.
 */
function placedXlsxTable(ws: Worksheet, ctx: ReportContext, data: SheetData, grid: TableGrid, row: number, col: number): number {
  const brand = argb(ctx.brandColor);
  const theme = themeOf(ctx.theme);
  const cols = grid.weights.length;
  const ink = argb(brandTextColor(ctx.brandColor));
  // the table's look (its Table style, or the report's). A table without a style keeps Excel's
  // own Calibri 11 as it always has: no font name or size, no row heights. With a style every
  // font object carries its font and size, since setting cell.font replaces the whole object.
  const look = tableLook(grid.style, theme, ctx.brandColor);
  const m = grid.metrics;
  const base = look.styled ? { name: TABLE_FONTS[look.font].office, family: TABLE_FONTS[look.font].excelFamily, size: m.fontSize } : {};
  const text = look.text ? argb(look.text) : undefined;
  // rows are shared with the visuals beside the table (and charts are placed counting 20 px
  // rows), so a row only ever grows, never below Excel's 15 pt
  const tall = (r: number, pt: number) => {
    if (!look.styled) return;
    const rw = ws.getRow(r);
    rw.height = Math.max(rw.height ?? 15, pt);
  };
  if (look.styled && m.fontSize > 11) {
    // big text: widen the table's own columns so words aren't cut and numbers don't show ####
    // (weights are characters at Excel's 11 pt; monospace characters are wider)
    const k = (m.fontSize / 11) * (look.font === 'mono' ? 1.15 : 1);
    grid.weights.forEach((w, i) => {
      const column = ws.getColumn(col + i);
      column.width = Math.max(column.width ?? 9, Math.min(MAX_COL_WIDTH, w * k));
    });
  }
  // the table's columns (a grouping column becomes the bands) and their Excel formats
  const g = grid.form ? undefined : groupSheet(data);
  const columns = g?.columns ?? [];
  const all = g ? g.groups.flatMap((x) => x.rows) : [];
  const formats: ColumnFormat[] = columns.map((c, i) => {
    const override = c.preset && c.preset !== 'auto' ? presetExcelFormat(c.preset, c.symbol ?? '$') : undefined;
    const fmt: ColumnFormat = override
      ? { kind: presetKind(c.preset!) === 'date' ? 'date' : 'number', excelFormat: override }
      : inferColumnFormat(c.dataType, all.map((r) => r[i]));
    if (fmt.kind !== 'number' || !fmt.excelFormat) return fmt;
    const negatives = withNegativeStyle(fmt.excelFormat, ctx.negatives);
    return { ...fmt, excelFormat: ctx.zeroDash ? withZeroDash(negatives) : negatives };
  });
  let r = row;
  if (grid.headers) {
    grid.headers.forEach((h, i) => {
      const cell = ws.getCell(r, col + i);
      cell.value = h;
      cell.alignment = { wrapText: true, vertical: 'bottom', horizontal: grid.numeric[i] ? 'right' : 'left' };
      // no header fill (Minimal, unless the table sets one): the brand rule under it instead
      cell.font = { ...base, bold: true, color: { argb: argb(look.headText) } };
      if (look.headFill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(look.headFill) } };
      else cell.border = { bottom: { style: 'medium', color: { argb: brand } } };
    });
    tall(r, m.headerPt);
    r++;
  }
  // runs of data rows (for the colour scales: never over bands or totals)
  const runs: Array<{ from: number; to: number }> = [];
  for (const l of grid.lines) {
    if (l.kind === 'band' || l.kind === 'title') {
      const band = l.kind === 'band';
      if (cols > 1) ws.mergeCells(r, col, r, col + cols - 1);
      const cell = ws.getCell(r, col);
      cell.value = l.text;
      // bands and record headings keep the brand colours, in the table's font (a heading a size up)
      cell.font = { ...base, ...(look.styled && !band ? { size: m.titleSize } : {}), bold: true, color: { argb: !band && l.style?.color ? argb(l.style.color) : ink } };
      const fill = band ? (theme.bandFill ? tintArgb(ctx.brandColor, 0.88) : undefined) : l.style?.fill ? argb(l.style.fill) : tintArgb(ctx.brandColor, 0.93);
      if (fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
      if (band && !theme.bandFill) cell.border = { bottom: { style: 'thin', color: { argb: brand } } };
    } else {
      const total = l.role === 'total' || l.role === 'grand';
      if (l.role === 'row') {
        const last = runs[runs.length - 1];
        if (last && last.to === r - 1) last.to = r;
        else runs.push({ from: r, to: r });
      }
      l.cells.forEach((c, i) => {
        const cell = ws.getCell(r, col + i);
        const fmt = formats[i];
        const numeric = fmt && (typeof c.value === 'number' || c.value instanceof Date);
        cell.value = fmt && !grid.form && c.text && !(total && i === 0 && typeof c.value !== 'number') ? excelValue(numeric ? c.value : c.text, c.text, numeric ? fmt : { kind: 'text' } as ColumnFormat) : c.text;
        if (numeric && fmt.excelFormat) cell.numFmt = fmt.excelFormat;
        cell.alignment = { horizontal: c.align, vertical: 'top', ...(grid.form && !c.label ? { wrapText: true } : {}) };
        // a conditional format's colour wins, then a Form label's grey, then the table's text colour
        const color = c.style?.color ? argb(c.style.color) : c.label ? MUTED : text;
        const bold = !!c.style?.bold || total;
        if (look.styled || color || bold || c.doubleUnderline) cell.font = { ...base, ...(color ? { color: { argb: color } } : {}), ...(bold ? { bold: true } : {}), ...(c.doubleUnderline ? { underline: 'double' as const } : {}) };
        const fill = c.style?.fill ? argb(c.style.fill) : l.stripe && look.stripes ? 'FFF5F7FA' : undefined;
        if (fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
        if (total) cell.border = { top: { style: 'thin', color: { argb: LINE } } };
        else if (!grid.form && theme.rowLines !== 'none') cell.border = { bottom: { style: 'hair', color: { argb: LINE } } };
      });
    }
    tall(r, m.rowPt);
    r++;
  }
  // background colour scales: Excel's own, so they follow the numbers if they're edited
  columns.forEach((c, i) => {
    const sc = c.scale;
    if (!sc || sc.target === 'text' || !runs.length) return;
    const letter = ws.getColumn(col + i).letter;
    const point = (typed: boolean, v: number | undefined, auto: 'min' | 'max' | 'percent') =>
      typed && v !== undefined ? { type: 'num' as const, value: v } : auto === 'percent' ? { type: 'percent' as const, value: 50 } : { type: auto };
    const cfvo = sc.colors.length === 3 ? [point(sc.typed.min, sc.lo, 'min'), point(sc.typed.mid, sc.mid, 'percent'), point(sc.typed.max, sc.hi, 'max')] : [point(sc.typed.min, sc.lo, 'min'), point(sc.typed.max, sc.hi, 'max')];
    ws.addConditionalFormatting({
      ref: runs.map((x) => `${letter}${x.from}:${letter}${x.to}`).join(' '),
      rules: [{ type: 'colorScale', priority: 1, cfvo, color: sc.colors.map((h) => ({ argb: argb(h) })) } as never],
    });
  });
  return r - row;
}

/** Excel's paper size for the report's page: A4 (9), Letter (1) or Legal (5). */
function paperOf(g: { width: number; height: number }): number {
  const long = Math.max(g.width, g.height);
  return long > 950 ? 5 : long < 820 ? 1 : 9;
}

/** A Tableau text or highlight table from (row, col), 1-based. Returns its rows. */
function placedXlsxCross(ws: Worksheet, t: CrossTable, row: number, col: number): number {
  const nRow = Math.max(1, t.rowFields.length);
  [...t.rowFields, ...t.colKeys].forEach((h, i) => {
    const cell = ws.getCell(row, col + i);
    cell.value = h;
    cell.font = { bold: true, size: 9 };
    cell.alignment = { wrapText: true, vertical: 'bottom', horizontal: i < nRow ? 'left' : 'right' };
    cell.border = { bottom: { style: 'thin', color: { argb: LINE } } };
  });
  // the page's grid columns are narrow: labels wrap, numbers shrink to fit rather than being cut
  t.rows.forEach((r, ri) => {
    r.keys.forEach((k, i) => {
      const cell = ws.getCell(row + 1 + ri, col + i);
      cell.value = k;
      cell.font = { size: 9 };
      cell.alignment = { wrapText: true, vertical: 'middle' };
    });
    r.cells.forEach((c, i) => {
      const cell = ws.getCell(row + 1 + ri, col + nRow + i);
      cell.value = c?.text ?? '';
      cell.alignment = { horizontal: 'right', vertical: 'middle', shrinkToFit: true };
      if (c?.fill) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(c.fill) } };
      cell.font = c?.ink ? { size: 9, color: { argb: argb(c.ink) } } : { size: 9 };
    });
  });
  return t.rows.length + 1;
}

/** The column (0-based) and the offset in it (px) where a drawing `px` from the left edge starts. */
function columnAt(ws: Worksheet, px: number): { col: number; colOff: number } {
  let col = 0;
  for (let w = columnPxOf(ws, 1); px >= w; w = columnPxOf(ws, ++col + 1)) px -= w;
  return { col, colOff: px };
}

const columnPxOf = (ws: Worksheet, col: number) => Math.trunc((ws.getColumn(col).width ?? 8.43) * 7 + 5);

/** Height of rows `from`..`to` in px (a row without its own height is 15 pt). */
function rowsPx(ws: Worksheet, from: number, to: number): number {
  let px = 0;
  for (let r = from; r <= to; r++) px += ((ws.getRow(r).height ?? 15) * 96) / 72;
  return px;
}

/**
 * How many columns, from A, a drawing `px` wide covers. Excel draws a column of width w
 * (characters of Calibri 11) as trunc(7w + 5) px; a column with no width set is 8.43 (64 px).
 */
function columnsUnder(ws: Worksheet, px: number): number {
  let cols = 0;
  for (let covered = 0; covered < px; ) covered += Math.trunc((ws.getColumn(++cols).width ?? 8.43) * 7 + 5);
  return cols;
}

/**
 * "<sheet> chart", within Excel's 31 characters: a long name is cut at a word and marked
 * ("Balance and Cashflow… chart"), never cut mid-word or losing "chart".
 */
function chartTabName(title: string, used: Set<string>): string {
  let base = title.replace(/[:\\/?*[\]]/g, ' ').replace(/\s+/g, ' ').trim();
  if (base.length > 25) {
    const cut = base.slice(0, 24);
    const space = cut.lastIndexOf(' ');
    base = (space >= 10 ? cut.slice(0, space) : cut).trimEnd() + '…';
  }
  return tabName(`${base} chart`, used);
}

/**
 * 5d: Cover tab: logo, title, subtitle, note and date (when a cover page is on), then a
 * contents list (when contents is on) whose entries jump to each tab and each group's band.
 */
function fillCover(
  ws: Worksheet,
  ctx: ReportContext,
  tabs: Array<{ name: string; title: string; bands: Array<{ label: string; row: number }> }>,
  logo?: PlacedLogo,
): void {
  const brand = argb(ctx.brandColor); // rules
  const ink = argb(brandTextColor(ctx.brandColor)); // brand-coloured text, readable for light colours
  ws.getColumn(1).width = 4;
  ws.getColumn(2).width = 60;
  ws.getColumn(3).width = 14;
  ws.views = [{ showGridLines: false }];
  ws.addRow([]);
  if (ctx.coverPage) {
    if (logo) {
      const logoRow = ws.addRow([]);
      logoRow.height = (logo.height * 72) / 96 + 8;
      ws.addImage(logo.id, { tl: { col: 1, row: logoRow.number - 1 }, ext: { width: logo.width, height: logo.height } });
    }
    ws.addRow([]);
    const title = ws.addRow(['', ctx.title]);
    title.getCell(2).font = { bold: true, size: 22, color: { argb: ink } };
    title.height = 30;
    if (ctx.subtitle) ws.addRow(['', ctx.subtitle]).getCell(2).font = { size: 13, color: { argb: MUTED } };
    const note = (ctx.coverNote ?? '').trim();
    if (note) {
      ws.addRow([]);
      for (const line of note.split(/\r?\n/)) ws.addRow(['', line]).getCell(2).font = { size: 11 };
    }
    ws.addRow([]);
    ws.addRow(['', `Generated ${formatGenerated(ctx)} · PixelPrint`]).getCell(2).font = { size: 9, color: { argb: MUTED } };
    ws.addRow([]);
  }
  if (ctx.contents) {
    const head = ws.addRow(['', 'Contents']);
    head.getCell(2).font = { bold: true, size: 14, color: { argb: ink } };
    head.getCell(2).border = { bottom: { style: 'thin', color: { argb: brand } } };
    // Excel's own HYPERLINK() formula, not ExcelJS hyperlinks: ExcelJS stores an in-workbook
    // target as an external link plus a location that keeps the "#", which Excel can't follow.
    const quote = (s: string) => s.replace(/"/g, '""');
    const link = (text: string, target: string, indent: boolean) => {
      const label = (indent ? '    ' : '') + text;
      const row = ws.addRow(['', { formula: `HYPERLINK("${quote(target)}","${quote(label)}")`, result: label }]);
      row.getCell(2).font = { color: { argb: indent ? 'FF2B6CB0' : ink }, underline: true, bold: !indent };
    };
    for (const t of tabs) {
      const sheetRef = `'${t.name.replace(/'/g, "''")}'`;
      link(t.title, `#${sheetRef}!A1`, false);
      if (ctx.contentsGroups ?? true) for (const b of t.bands) link(b.label, `#${sheetRef}!A${b.row}`, true);
    }
  }
  ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

interface PlacedLogo {
  id: number;
  width: number;
  height: number;
}

/** Register the logo once per workbook, sized to a fixed height (pixels). */
async function placeLogo(wb: Workbook, dataUrl: string): Promise<PlacedLogo | undefined> {
  try {
    const bitmap = await createImageBitmap(await (await fetch(dataUrl)).blob());
    const height = LOGO_HEIGHT_PX;
    const width = Math.round((bitmap.width / bitmap.height) * height);
    const extension = dataUrl.startsWith('data:image/png') ? 'png' : 'jpeg';
    return { id: wb.addImage({ base64: dataUrl, extension }), width, height };
  } catch {
    return undefined; // a broken logo must not stop the export
  }
}

function argb(hex: string): string {
  return 'FF' + hex.replace('#', '').toUpperCase();
}

/** Brand colour mixed with white (amount 0..1 of white), as ARGB. */
function tintArgb(hex: string, amount: number): string {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex);
  if (!m) return 'FFF5F7FA';
  return 'FF' + m.slice(1).map((h) => Math.round(parseInt(h, 16) + (255 - parseInt(h, 16)) * amount).toString(16).padStart(2, '0')).join('').toUpperCase();
}

// Excel SUBTOTAL function numbers (1–11 range: includes rows hidden by the outline).
const SUBTOTAL_CODE = { sum: 9, avg: 1, count: 2, max: 4, min: 5 } as const;

/** Builds one tab; returns where each group's band row is (5d: links from the contents). */
function addSheetTab(ws: Worksheet, ctx: ReportContext, data: SheetData, logo?: PlacedLogo, note?: string): Array<{ label: string; row: number }> {
  const bands: Array<{ label: string; row: number }> = [];
  const brand = argb(ctx.brandColor); // fills, rules
  const ink = argb(brandTextColor(ctx.brandColor)); // brand-coloured text, readable for light colours
  const g = groupSheet(data); // 5a: groups + totals (ungrouped = one group)
  const allRows = g.groups.flatMap((grp) => grp.rows);
  const formats: ColumnFormat[] = g.columns.map((c, i) => {
    // template override (Phase 4c) wins over the format inferred from Tableau's text
    const override = c.preset && c.preset !== 'auto' ? presetExcelFormat(c.preset, c.symbol ?? '$') : undefined;
    const fmt: ColumnFormat = override
      ? { kind: presetKind(c.preset!) === 'date' ? 'date' : 'number', excelFormat: override, ...(presetKind(c.preset!) !== 'date' && valuesDisagreeWithText(allRows.map((r) => r[i])) ? { fromText: true } : {}) }
      : inferColumnFormat(c.dataType, allRows.map((r) => r[i]));
    if (fmt.kind !== 'number' || !fmt.excelFormat) return fmt;
    const negatives = withNegativeStyle(fmt.excelFormat, ctx.negatives);
    return { ...fmt, excelFormat: ctx.zeroDash ? withZeroDash(negatives) : negatives }; // 6f: zero section "–"
  });
  const headers = g.columns.map((c) => c.label ?? cleanColumnName(c.name));
  const lastCol = Math.max(headers.length, 2);

  // --- logo (own row) + title block ---
  if (logo) {
    const logoRow = ws.addRow([]);
    logoRow.height = (logo.height * 72) / 96 + 4; // px → points
    ws.addImage(logo.id, { tl: { col: 0, row: logoRow.number - 1 }, ext: { width: logo.width, height: logo.height } });
  }
  const title = ws.addRow([ctx.title]);
  title.font = { bold: true, size: 14, color: { argb: ink } };
  ws.mergeCells(title.number, 1, title.number, lastCol);
  if (ctx.subtitle) ws.addRow([ctx.subtitle]).font = { size: 10, color: { argb: MUTED } };
  ws.addRow([data.displayName ?? data.sheet]).font = { bold: true, size: 11 };
  const meta = ws.addRow([`Generated ${formatGenerated(ctx)} · ${data.rows.length.toLocaleString(REPORT_LOCALE)} rows · PixelPrint`]);
  meta.font = { size: 9, color: { argb: MUTED } };
  if (note) ws.addRow([note]).font = { italic: true, size: 9, color: { argb: MUTED } };
  ws.addRow([]);

  // --- filters & parameters (what the numbers are filtered by) ---
  addKeyValueBlock(
    ws,
    'Filters applied',
    filtersForSheet(ctx, data.sheet).map((f) => [f.field.replace(/^\.+/, ''), f.description, f.isAll]),
    NO_FILTERS_TEXT,
    ink,
  );
  if (ctx.parameters.length > 0) {
    addKeyValueBlock(ws, 'Parameters', ctx.parameters.map((p) => [p.name, p.value, false]), '', ink);
  }

  // 5f: Form layout: record blocks instead of the data table
  if (data.layout?.form) {
    addFormBlocks(ws, buildFormModel(data, ctx), ctx, bands);
    ws.pageSetup = { orientation: 'portrait', paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 } };
    ws.headerFooter = {
      oddHeader: `&L&8${escapeHeader(ctx.title)}&R&8${escapeHeader(data.displayName ?? data.sheet)}`,
      oddFooter: `&L&8${escapeHeader([ctx.footerText.trim(), 'PixelPrint'].filter(Boolean).join(' · '))}&R&8Page &P of &N`,
    };
    return bands;
  }

  // --- data table ---
  const headerRow = ws.addRow(headers);
  const theme = themeOf(ctx.theme); // 6e
  headerRow.eachCell((cell) => {
    if (theme.headerFill) {
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: brand } };
      cell.font = { bold: true, color: { argb: argb(contrastText(ctx.brandColor)) } };
    } else {
      cell.font = { bold: true, color: { argb: ink } };
      cell.border = { bottom: { style: 'medium', color: { argb: brand } } };
    }
    cell.alignment = { vertical: 'middle', wrapText: true };
  });

  // Number/date formats and alignment per column. Set BEFORE the data rows: new cells take
  // the column style, while ExcelJS's column setters would overwrite cells added earlier
  // (e.g. the totals' own formats).
  formats.forEach((fmt, i) => {
    const col = ws.getColumn(i + 1);
    if (fmt.excelFormat) col.numFmt = fmt.excelFormat;
    if (fmt.kind === 'number' || g.columns[i]?.total) col.alignment = { horizontal: 'right' };
  });
  // the header and title rows must not inherit number formats or alignment: ExcelJS's column
  // setters restyle cells added earlier, so a NUMBER column first (e.g. Balance) right-aligned the
  // title block in column A, which then ran off the left edge (found 2026-11-17)
  for (let r = 1; r <= headerRow.number; r++) {
    ws.getRow(r).eachCell((c) => {
      c.numFmt = 'General';
      if (r < headerRow.number) c.alignment = { ...c.alignment, horizontal: 'left' };
    });
  }
  headerRow.eachCell((c) => (c.alignment = { vertical: 'middle', wrapText: true, horizontal: formats[Number(c.col) - 1]?.kind === 'number' ? 'right' : 'left' }));

  if (data.rows.length === 0) {
    ws.addRow(['No data for the current filters']).font = { italic: true, color: { argb: MUTED } };
  }

  // 5a: like Excel's Data → Subtotal: band row per group, rows on outline level 1, live
  // SUBTOTAL() formulas (they skip other SUBTOTALs, so the grand total stays right).
  const wording = totalWording(g);
  const labelCol = totalLabelColumn(g);
  const firstDataRow = ws.rowCount + 1;
  // `final` (6f) = the sheet's last total: grand total, or each group total when there is none
  const totalRow = (cells: Array<Cell | null>, label: string, from: number, to: number, final: boolean) => {
    const row = ws.addRow(
      cells.map((cell, i) => {
        const kind = g.columns[i].total;
        if (i === labelCol) return label;
        if (!kind || !cell || cell.value === null || to < from) return null;
        const letter = ws.getColumn(i + 1).letter;
        return { formula: `SUBTOTAL(${SUBTOTAL_CODE[kind]},${letter}${from}:${letter}${to})`, result: cell.value as number };
      }),
    );
    row.font = { bold: true };
    row.eachCell({ includeEmpty: true }, (c, col) => {
      // totals take the column's cell rules and red negatives (5b), never row rules
      const s = col - 1 === labelCol ? undefined : cellStyle(g.columns[col - 1], cells[col - 1], undefined, negativeRed, { scale: false });
      if (s?.fill || theme.headerFill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: s?.fill ? argb(s.fill) : tintArgb(ctx.brandColor, 0.93) } };
      if (s?.color) c.font = { bold: true, color: { argb: argb(s.color) } };
      c.border = { top: { style: 'thin', color: { argb: brand } } };
      const kind = g.columns[col - 1]?.total;
      if (!kind) return;
      // 6f: Excel's own "Double Accounting" underline under the final total's numbers
      if (final && ctx.accountingTotals) c.font = { ...(c.font ?? { bold: true }), bold: true, underline: 'doubleAccounting' };
      // "Avg " etc. as a number-format literal when kinds are mixed, so the cell stays a number
      const base = kind === 'count' ? (ctx.zeroDash ? withZeroDash('#,##0') : '#,##0') : (formats[col - 1].excelFormat ?? 'General');
      const prefix = wording.prefix(col - 1);
      // the zero section is a literal already ("–"): merge it into one literal ("Avg –")
      c.numFmt = prefix ? base.split(';').map((s) => (s === `"${ZERO_DASH}"` ? `"${prefix} ${ZERO_DASH}"` : `"${prefix} "${s}`)).join(';') : base;
    });
  };

  // 5b: conditional formatting as fixed cell styles, decided by the same engine as the PDF
  const negativeRed = !!ctx.negativeRed;
  const dataRow = (r: Cell[]) => {
    const row = ws.addRow(r.map((cell, i) => excelValue(cell.value, cell.text, formats[i])));
    const rs = rowStyle(g.columns, r);
    r.forEach((cell, i) => {
      const s = cellStyle(g.columns[i], cell, rs, negativeRed);
      if (!s) return;
      const c = row.getCell(i + 1);
      if (s.fill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: argb(s.fill) } };
      if (s.color || s.bold) c.font = { ...(s.bold ? { bold: true } : {}), ...(s.color ? { color: { argb: argb(s.color) } } : {}) };
    });
    return row;
  };

  if (!g.groupColumn) {
    for (const r of allRows) dataRow(r);
    if (g.grand) totalRow(g.grand, `Grand ${wording.word.toLowerCase()}`, firstDataRow, ws.rowCount, true);
  } else {
    const groupLabel = g.groupColumn.label ?? cleanColumnName(g.groupColumn.name);
    for (const grp of g.groups) {
      const keyText = grp.key?.text || '(blank)';
      const band = ws.addRow([`${groupLabel}: ${keyText}  ·  ${grp.rows.length.toLocaleString(REPORT_LOCALE)} rows`]);
      band.font = { bold: true, color: { argb: ink } };
      band.eachCell({ includeEmpty: true }, (c) => {
        if (theme.bandFill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: tintArgb(ctx.brandColor, 0.88) } };
        else c.border = { bottom: { style: 'thin', color: { argb: brand } } };
        c.numFmt = 'General';
        c.alignment = { horizontal: 'left' };
      });
      ws.mergeCells(band.number, 1, band.number, lastCol);
      bands.push({ label: keyText, row: band.number });
      const from = ws.rowCount + 1;
      for (const r of grp.rows) dataRow(r).outlineLevel = 1;
      if (g.hasTotals) totalRow(grp.totals, `${wording.word} ${keyText}`, from, ws.rowCount, !g.grand);
    }
    if (g.grand) totalRow(g.grand, `Grand ${wording.word.toLowerCase()}`, firstDataRow, ws.rowCount, true);
    // Do NOT set ws.properties.outlineProperties: ExcelJS writes <outlinePr> after
    // <pageSetUpPr> (needed for fit-to-page), which breaks the schema order, and Excel then
    // says the file is damaged (Phase 5a test). Totals below the detail is Excel's default anyway.
    ws.properties.outlineLevelRow = 1; // outline depth, so the 1/2 buttons appear
  }

  setColumnWidths(ws, headers, { ...data, columns: g.columns, rows: allRows }, lastCol);

  // freeze the header, add filter dropdowns (flat tables only: band/total rows would break them), print setup
  ws.views = [{ state: 'frozen', ySplit: headerRow.number }];
  if (headers.length > 0 && data.rows.length > 0 && !g.groupColumn && !g.grand) {
    ws.autoFilter = { from: { row: headerRow.number, column: 1 }, to: { row: headerRow.number, column: headers.length } };
  }
  ws.pageSetup = {
    orientation: headers.length > 6 ? 'landscape' : 'portrait',
    paperSize: 9, // A4
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    printTitlesRow: `${headerRow.number}:${headerRow.number}`, // repeat the header on every printed page
    margins: { left: 0.4, right: 0.4, top: 0.6, bottom: 0.6, header: 0.3, footer: 0.3 },
  };
  ws.headerFooter = {
    oddHeader: `&L&8${escapeHeader(ctx.title)}&R&8${escapeHeader(data.displayName ?? data.sheet)}`,
    oddFooter: `&L&8${escapeHeader([ctx.footerText.trim(), 'PixelPrint'].filter(Boolean).join(' · '))}&R&8Page &P of &N`,
  };
  return bands;
}

/**
 * 5f: one block per record: title row (merged, tinted), then lines of label/value pairs
 * (labels grey, values as shown in the report). A row rule (5b) tints the whole record;
 * cell rules colour their value. Group bands are recorded for the Cover tab's links (5d).
 */
function addFormBlocks(ws: Worksheet, m: FormModel, ctx: ReportContext, bands: Array<{ label: string; row: number }>): void {
  const cols = m.perLine * 2;
  for (let k = 0; k < m.perLine; k++) {
    ws.getColumn(k * 2 + 1).width = 24;
    ws.getColumn(k * 2 + 2).width = 30;
  }
  const fillOf = (hex: string) => ({ type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: argb(hex) } });
  if (m.recordCount === 0) {
    ws.addRow(['No data for the current filters']).font = { italic: true, color: { argb: MUTED } };
    return;
  }
  for (const g of m.groups) {
    if (g.band) {
      const band = ws.addRow([`${g.band.label}: ${g.band.value}  ·  ${g.band.rows.toLocaleString(REPORT_LOCALE)} records`]);
      band.font = { bold: true, color: { argb: argb(brandTextColor(ctx.brandColor)) } };
      for (let c = 1; c <= cols; c++) band.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: tintArgb(ctx.brandColor, 0.88) } };
      ws.mergeCells(band.number, 1, band.number, cols);
      bands.push({ label: g.band.value, row: band.number });
    }
    for (const r of g.records) {
      const recordFill = r.titleStyle?.fill;
      if (r.title !== undefined) {
        const t = ws.addRow([r.title]);
        t.font = { bold: true, size: 12, color: { argb: r.titleStyle?.color ? argb(r.titleStyle.color) : argb(brandTextColor(ctx.brandColor)) } };
        for (let c = 1; c <= cols; c++) {
          const cell = t.getCell(c);
          cell.fill = recordFill ? fillOf(recordFill) : { type: 'pattern', pattern: 'solid', fgColor: { argb: tintArgb(ctx.brandColor, 0.93) } };
          cell.border = { bottom: { style: 'thin', color: { argb: argb(ctx.brandColor) } } };
        }
        ws.mergeCells(t.number, 1, t.number, cols);
      }
      for (const line of formLines(r.fields, m.perLine)) {
        const row = ws.addRow(line.flatMap((f) => [f.label, f.text]));
        for (let c = 1; c <= cols; c++) {
          const cell = row.getCell(c);
          const f = line[Math.floor((c - 1) / 2)];
          const isValue = c % 2 === 0;
          const style = isValue ? f?.style : undefined;
          if (style?.fill) cell.fill = fillOf(style.fill);
          else if (recordFill) cell.fill = fillOf(recordFill);
          cell.font = isValue ? { bold: !!style?.bold, ...(style?.color ? { color: { argb: argb(style.color) } } : {}) } : { size: 9, color: { argb: MUTED } };
          cell.alignment = { horizontal: 'left', vertical: 'top', wrapText: true };
          cell.border = { bottom: { style: 'hair', color: { argb: LINE } } };
        }
      }
      ws.addRow([]);
    }
  }
}

function addKeyValueBlock(ws: Worksheet, heading: string, rows: Array<[string, string, boolean]>, emptyText: string, brand: string): void {
  ws.addRow([heading]).font = { bold: true, color: { argb: brand } };
  if (rows.length === 0) {
    ws.addRow([emptyText]).font = { color: { argb: MUTED } };
  }
  for (const [key, value, muted] of rows) {
    const row = ws.addRow([key, value]);
    row.getCell(1).font = { color: { argb: MUTED } };
    if (muted) row.getCell(2).font = { color: { argb: MUTED } };
    row.getCell(2).alignment = { wrapText: false };
    row.eachCell((c) => (c.border = { bottom: { style: 'hair', color: { argb: LINE } } }));
  }
  ws.addRow([]);
}

function excelValue(value: unknown, text: string, fmt: ColumnFormat): string | number | boolean | Date | null {
  if (value === null) return null; // blank instead of Tableau's "Null"
  switch (fmt.kind) {
    case 'number':
      // a bin: the bin's start shown in the text, not its index (still a real number)
      if (fmt.fromText) return numberInText(text)?.value ?? text;
      return typeof value === 'number' ? value : text;
    case 'date':
      return toExcelDate(value) ?? text;
    case 'bool':
      return typeof value === 'boolean' ? value : text;
    default:
      return text;
  }
}

function setColumnWidths(ws: Worksheet, headers: string[], data: SheetData, lastCol: number): void {
  const sample = data.rows.slice(0, 500);
  for (let i = 0; i < lastCol; i++) {
    const longest = Math.max(headers[i]?.length ?? 0, ...sample.map((r) => r[i]?.text.length ?? 0));
    ws.getColumn(i + 1).width = Math.min(MAX_COL_WIDTH, Math.max(10, longest + 2));
  }
}

function tabName(sheet: string, used: Set<string>): string {
  // Excel: max 31 chars, none of : \ / ? * [ ], unique (case-insensitive)
  const base = sheet.replace(/[:\\/?*[\]]/g, ' ').trim().slice(0, 31) || 'Sheet';
  let name = base;
  for (let n = 2; used.has(name.toLowerCase()); n++) name = `${base.slice(0, 31 - String(n).length - 1)} ${n}`;
  used.add(name.toLowerCase());
  return name;
}

function escapeHeader(text: string): string {
  return text.replace(/&/g, '&&');
}
