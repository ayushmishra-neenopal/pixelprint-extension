// Dev tool: build a PixelPrint PDF from a Tableau CSV export with the real PDF code,
// then render chosen pages to PNG for visual checks (seed of roadmap Q5, visual regression).
//
// Usage: npm run sample-pdf -- <tableau.csv> <outDir> [pages=1,2,last] [A4|LETTER|LEGAL] [auto|portrait|landscape]
// Optional branding via environment: PP_BRAND=#0F766E  PP_NEGATIVES=brackets|minus|tableau  PP_LOGO=<image.png|jpg>
//                                    PP_TITLE="…"  PP_FOOTER="…"
//                                    PP_CHART_IMAGES=1: Office charts as pictures (checks the fallback)
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import { buildPdf, type PdfOptions } from '../src/export/pdf';
import { buildWorkbook } from '../src/export/xlsx';
import { buildDocx } from '../src/export/docx';
import { buildPptx } from '../src/export/pptx';
import { setChartImageOptions } from '../src/export/chartImage';
import type { ReportContext } from '../src/report/context';
import type { CondRule } from '../src/report/conditional';
import { pivotMeasures } from '../src/report/pivot';
import { pageLayout, sheetChartRoom } from '../src/report/page';
import type { ChartSetting } from '../src/report/template';
import { buildSheetChart } from '../src/charts/model';
import { renderSheetCharts } from '../src/charts/render';
import type { Cell, SheetData } from '../src/tableau/sheets';

// Office charts that fall back to pictures: draw the SVG with the canvas library (no browser here)
setChartImageOptions({
  forceImages: process.env.PP_CHART_IMAGES === '1',
  rasterize: async (svg, width, height) => {
    const img = await loadImage(Buffer.from(svg));
    const canvas = createCanvas(width * 2, height * 2);
    const g = canvas.getContext('2d');
    g.fillStyle = '#FFFFFF';
    g.fillRect(0, 0, canvas.width, canvas.height);
    g.drawImage(img, 0, 0, canvas.width, canvas.height);
    return new Uint8Array(canvas.toBuffer('image/png'));
  },
});

const [csvPath, outDir, pagesArg = '1,2,last', pageSize = 'A4', orientation = 'auto'] = process.argv.slice(2);
if (!csvPath || !outDir) throw new Error('Usage: <tableau.csv> <outDir> [pages] [pageSize] [orientation]');

const lines = readFileSync(csvPath, 'utf8').replace(/^﻿/, '').trim().split(/\r?\n/).map(parseCsvLine);
const header = lines[0];
const body = lines.slice(1);
// Column types guessed from the text, like Tableau would report them.
const isNum = header.map((_, i) => body.every((r) => !r[i] || r[i] === 'Null' || /^[($-]*[^\d]?-?[\d,]+(\.\d+)?\)?\s*$/.test(r[i])));
const isDate = header.map((_, i) => body.every((r) => !r[i] || r[i] === 'Null' || /^\d{2}-[A-Za-z]{3}-\d{2}$/.test(r[i])));
const MON: Record<string, number> = { Jan: 0, Feb: 1, Mar: 2, Apr: 3, May: 4, Jun: 5, Jul: 6, Aug: 7, Sep: 8, Oct: 9, Nov: 10, Dec: 11 };
// Dates become real Date values, as Tableau's nativeValue (5c charts need them)
const toDate = (t: string) => {
  const [d, m, y] = t.split('-');
  return new Date(Date.UTC(2000 + Number(y), MON[m], Number(d)));
};
const toCell = (t: string, i: number): Cell =>
  !t || t === 'Null'
    ? { text: '', value: null }
    : isNum[i]
      ? { text: t, value: Number(t.replace(/[^\d.-]/g, '')) * (t.includes('(') ? -1 : 1) }
      : isDate[i]
        ? { text: t, value: toDate(t) }
        : { text: t, value: t };

const env = process.env;
// Same pivot the extension applies to Measure Names / Measure Values crosstabs (no-op otherwise).
const pivoted: SheetData = pivotMeasures({
  sheet: 'Sample sheet (from CSV)',
  columns: header.map((name, i) => ({ name, id: String(i), dataType: isDate[i] ? 'date' : isNum[i] ? 'float' : 'string' })),
  rows: body.map((r) => r.map(toCell)),
  totalRows: body.length,
  isComplete: true,
});
// Phase 5a layout via environment: PP_GROUP="<column>"  PP_TOTALS="<column>=sum|avg|min|max|count;…"
//                                  PP_PAGEBREAK=1  PP_GRAND=0
// Phase 5b: PP_RULES="<column>|<op>|<value>|<style>|<cell or row>[|<value2>];…"  PP_NEGRED=1
const totals = new Map((env.PP_TOTALS ?? '').split(';').filter(Boolean).map((t) => t.split('=') as [string, string]));
const sheet: SheetData = {
  ...pivoted,
  // PP_SHEETNAME="<title>": the sheet's title in the report (as a template sets it), e.g. to test long tab names
  ...(env.PP_SHEETNAME ? { displayName: env.PP_SHEETNAME } : {}),
  layout: {
    pageBreakPerGroup: env.PP_PAGEBREAK === '1',
    grandTotal: env.PP_GRAND !== '0',
    // Phase 5f: PP_FORM=1|2|3 (pairs per line) turns on the Form layout; PP_RECORD_TITLE="<column>"; PP_FORMBREAK=1
    ...(env.PP_FORM ? { form: { perLine: Number(env.PP_FORM) as 1 | 2 | 3, pageBreak: env.PP_FORMBREAK === '1' } } : {}),
  },
  columns: pivoted.columns.map((c) => ({
    ...c,
    group: c.name === env.PP_GROUP || undefined,
    total: (totals.get(c.name) as SheetData['columns'][number]['total']) || undefined,
    rules: rulesFor(c.name),
    recordTitle: (!!env.PP_FORM && c.name === env.PP_RECORD_TITLE) || undefined,
  })),
};
const logoPath = env.PP_LOGO;
const logoMime = logoPath?.toLowerCase().endsWith('.png') ? 'image/png' : 'image/jpeg';
const ctx: ReportContext = {
  dashboard: 'Closing Ledger Balances and Daily Cashflow',
  title: env.PP_TITLE ?? 'Closing Ledger Balances and Daily Cashflow',
  subtitle: '',
  footerText: env.PP_FOOTER ?? '',
  templateRevision: 0,
  brandColor: env.PP_BRAND ?? '#1F4E79',
  logo: logoPath ? `data:${logoMime};base64,${readFileSync(logoPath).toString('base64')}` : '',
  negatives: (env.PP_NEGATIVES as ReportContext['negatives']) ?? 'tableau',
  negativeRed: env.PP_NEGRED === '1',
  // Phase 5d: PP_COVER=1  PP_NOTE="line 1|line 2"  PP_TOC=1  PP_TOCGROUPS=0  PP_WATERMARK="CONFIDENTIAL"
  coverPage: env.PP_COVER === '1',
  coverNote: (env.PP_NOTE ?? '').split('|').join('\n'), // "|" = new line
  contents: env.PP_TOC === '1',
  contentsGroups: env.PP_TOCGROUPS !== '0',
  watermark: env.PP_WATERMARK ?? '',
  // Phase 6e: PP_THEME=classic|modern|minimal
  theme: (env.PP_THEME as ReportContext['theme']) ?? 'classic',
  // Phase 6f: PP_ZERODASH=1 (zeros as "–"), PP_ACCTOTALS=1 (double underline under the final total)
  zeroDash: env.PP_ZERODASH === '1',
  accountingTotals: env.PP_ACCTOTALS === '1',
  generatedAt: new Date(),
  timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
  filters: [
    { field: '.Grp As Of Date', fieldId: '', kind: 'range', description: '01-Dec-24 to 28-Feb-25', isAll: false, sheets: ['Sample sheet (from CSV)'] },
    { field: 'Currency Code', fieldId: '', kind: 'categorical', description: 'Excluding AUD', isAll: false, sheets: ['Sample sheet (from CSV)'] },
    { field: 'File Bank', fieldId: '', kind: 'categorical', description: 'All', isAll: true, sheets: ['Sample sheet (from CSV)'] },
  ],
  parameters: [{ name: 'Select Dimension', value: 'Currency', dataType: 'string' }],
  tableauVersion: 'sample',
};

// Phase 5c: PP_CHART="x=<col>;split=<col>;series=<col>:<column|line|area>:<left|right>:<sum|avg|last|min|max>[:<#hex|brand>]|<col>:…;
//                    type=column|bar|line|area|combo;grain=none|week|month|quarter|year;place=above|below|only;height=S|M|L;
//                    title=…;legend=0|1;labels=0|1;panel=<col>;scale=own"
const chartSetting = parseChart(env.PP_CHART);
mkdirSync(outDir, { recursive: true });
if (chartSetting) {
  sheet.chart = buildSheetChart(sheet, { name: sheet.sheet, include: true, title: '', columns: [], chart: chartSetting }, { brandColor: ctx.brandColor, negatives: ctx.negatives });
  const layout = pageLayout({ pageSize, orientation } as PdfOptions, [sheet]);
  renderSheetCharts([sheet], layout.usableWidth, (name) => sheetChartRoom(layout, ctx, name));
  if (sheet.chart?.problem) console.warn('Chart problem:', sheet.chart.problem);
  if (sheet.chart?.svg) writeFileSync(join(outDir, 'chart.svg'), sheet.chart.svg);
}

const { blob, pageCount } = await buildPdf(ctx, [sheet], { pageSize, orientation } as PdfOptions);
if (env.PP_XLSX === '1') {
  // Same data through the real Excel code too. Placing the logo measures it with the browser's
  // createImageBitmap: stand in for it with the canvas library (5c-4: the chart joins the logo's drawing).
  (globalThis as { createImageBitmap?: unknown }).createImageBitmap = async (blob: Blob) => loadImage(Buffer.from(await blob.arrayBuffer()));
  mkdirSync(outDir, { recursive: true });
  writeFileSync(join(outDir, 'sample.xlsx'), await buildWorkbook(ctx, [sheet]));
}
if (env.PP_DOCX === '1') {
  // Phase 5e: Word through the real code; check it with scripts/office-check.ps1
  mkdirSync(outDir, { recursive: true });
  const docx = await buildDocx(ctx, [sheet], { pageSize, orientation } as PdfOptions);
  writeFileSync(join(outDir, 'sample.docx'), new Uint8Array(await docx.arrayBuffer()));
}
if (env.PP_PPTX === '1') {
  // Phase 5e: PowerPoint through the real code; check it with scripts/office-check.ps1
  mkdirSync(outDir, { recursive: true });
  const pptx = await buildPptx(ctx, [sheet]);
  writeFileSync(join(outDir, 'sample.pptx'), new Uint8Array(await pptx.arrayBuffer()));
}
mkdirSync(outDir, { recursive: true });
const bytes = new Uint8Array(await blob.arrayBuffer());
writeFileSync(join(outDir, 'sample.pdf'), bytes);

const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
const pdf = await pdfjs.getDocument({ data: bytes.slice() }).promise;
const wanted = pagesArg.split(',').map((p) => (p === 'last' ? pdf.numPages : Number(p)));
for (const n of wanted) {
  const page = await pdf.getPage(n);
  const viewport = page.getViewport({ scale: 1.5 });
  const canvas = createCanvas(viewport.width, viewport.height);
  await page.render({ canvas: canvas as unknown as HTMLCanvasElement, viewport }).promise;
  writeFileSync(join(outDir, `page-${n}.png`), canvas.toBuffer('image/png'));
}
console.log(JSON.stringify({ rows: body.length, pageCount, pdf: join(outDir, 'sample.pdf'), pages: wanted }));

function parseCsvLine(line: string): string[] {
  const out: string[] = [];
  let cell = '';
  let quoted = false;
  for (const ch of line) {
    if (ch === '"') quoted = !quoted;
    else if (ch === ',' && !quoted) {
      out.push(cell);
      cell = '';
    } else cell += ch;
  }
  out.push(cell);
  return out;
}

function parseChart(spec: string | undefined): ChartSetting | undefined {
  if (!spec) return undefined;
  const kv = new Map(spec.split(';').filter(Boolean).map((p) => [p.slice(0, p.indexOf('=')), p.slice(p.indexOf('=') + 1)] as [string, string]));
  const field = (name?: string) => (name ? { name } : undefined);
  return {
    placement: (kv.get('place') as ChartSetting['placement']) ?? 'above',
    type: (kv.get('type') as ChartSetting['type']) ?? 'combo',
    x: field(kv.get('x')),
    splitBy: field(kv.get('split')),
    panelBy: field(kv.get('panel')), // 5c-5 small multiples: one chart per value
    panelScale: kv.get('scale') === 'own' ? 'own' : undefined, // scale=own: each panel on its own scale
    series: (kv.get('series') ?? '').split('|').filter(Boolean).map((s) => {
      const [name, kind = 'column', axis = 'left', agg = 'sum', color] = s.split(':');
      return { name, kind, axis, agg, color } as ChartSetting['series'][number];
    }),
    grain: (kv.get('grain') as ChartSetting['grain']) ?? 'none',
    height: (kv.get('height') as ChartSetting['height']) ?? 'M',
    title: kv.get('title') ?? '',
    legend: kv.get('legend') !== '0',
    labels: kv.get('labels') === '1',
  };
}

function rulesFor(column: string): CondRule[] | undefined {
  const rules = (process.env.PP_RULES ?? '')
    .split(';')
    .filter(Boolean)
    .map((r) => r.split('|'))
    .filter(([col]) => col === column)
    .map(([, op, value, style, scope, value2]) => ({ op, value, value2, style, scope }) as CondRule);
  return rules.length ? rules : undefined;
}
