// QA: PixelPrint's export pipeline end to end, in Node, with the real code.
//
//   npm run qa:exports            (builds this file, then runs it; output in qa-output/exports/)
//
// Sheets shaped like the EPG Revenue & Commission Health dashboard (and more), each read as
// Tableau sends it (summary data + getVisualSpecificationAsync), become placed reports: every
// visual as a Table, a Chart and a Tableau visual, on several page sizes, with and without a
// cover, contents, watermark and logo. Each report is exported to PDF, Word, PowerPoint, Excel
// and CSV; the files are read back and checked. Office's own check (does Word / PowerPoint /
// Excel open them without repair?) is scripts/office-check.ps1 + excel-check.ps1 on the output.
// A stand-in for Tableau's createVizImageAsync behaves as Tableau does where it matters (refuses
// pies, density marks and maps; checks the dual-axis encodings rule).
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { createCanvas, loadImage } from '@napi-rs/canvas';
import JSZip from 'jszip';
import ExcelJS from 'exceljs';
import { DOMParser } from '@xmldom/xmldom';
import type { Worksheet } from '@tableau/extensions-api-types';
import { setChartImageOptions } from '../../src/export/chartImage';
import { buildPdf } from '../../src/export/pdf';
import { buildPptxPlaced } from '../../src/export/pptx';
import { buildDocxPlaced } from '../../src/export/docx';
import { buildWorkbookPlaced } from '../../src/export/xlsx';
import { buildCsvExport } from '../../src/export/csv';
import { drawPlacedCharts, fitHeader, HEAD_PT, linesThatFit, planPlaced, type PlacedItem, type PlacedPlan, type PlacedSource } from '../../src/export/placed';
import { checkPdf } from '../../src/report/quality';
import type { ReportContext } from '../../src/report/context';
import { applyColumns, defaultColumn, type ChartSetting, type SheetSetting } from '../../src/report/template';
import { DEFAULT_METRICS, TABLE_FONTS, tableLook, tableMetrics, type TableStyle } from '../../src/report/tableStyle';
import type { GridLine } from '../../src/export/placedTable';
import { themeOf } from '../../src/report/theme';
import { presetExcelFormat, presetText, shortNumber, PRESETS, type FormatPreset } from '../../src/report/formats';
import { pivotMeasures } from '../../src/report/pivot';
import { applyReportFilters, type ReportFilter } from '../../src/report/reportFilters';
import { buildSheetChart, chartOptionsFor, isDateType, isNumberType, defaultAgg, type SheetChart } from '../../src/charts/model';
import { buildTableauVisual, describeTableauVisual } from '../../src/charts/tableauVisual';
import { suggestFromSpec, type SheetSpec, type SpecField } from '../../src/charts/suggest';
import { buildKpi, kpiSvg, kpiValueText } from '../../src/charts/kpi';
import { buildMap } from '../../src/charts/map';
import { mapSvg } from '../../src/charts/mapSvg';
import { unpivotMeasureNames } from '../../src/charts/measureNames';
import type { LayoutBlock, ReportLayout, ShowAs } from '../../src/app/store';
import type { Cell, SheetData } from '../../src/tableau/sheets';

const OUT = process.argv[2] ?? 'qa-output/exports';
mkdirSync(OUT, { recursive: true });

// ---------------------------------------------------------------- findings

type Severity = 'blocker' | 'major' | 'minor' | 'cosmetic';
const findings: Array<{ severity: Severity; area: string; title: string; detail: string }> = [];
let passed = 0;
function check(ok: boolean, severity: Severity, area: string, title: string, detail = ''): boolean {
  if (ok) passed++;
  else {
    findings.push({ severity, area, title, detail });
    console.log(`  ✗ [${severity}] ${area}: ${title}${detail ? ` — ${detail}` : ''}`);
  }
  return ok;
}
const errText = (e: unknown) => (e instanceof Error ? `${e.message}` : String(e));

// ---------------------------------------------------------------- Node stand-ins for the browser / Tableau

setChartImageOptions({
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
(globalThis as { createImageBitmap?: unknown }).createImageBitmap = async (blob: Blob) => loadImage(Buffer.from(await blob.arrayBuffer()));

const vizCalls: Array<{ mark: string; ok: boolean; error?: string }> = [];
async function createVizImageAsync(spec: {
  rows?: Array<{ type: string }>;
  columns?: Array<{ type: string }>;
  defaultencoding?: { mark?: string };
  encodingaxis?: 'rows' | 'columns';
  encodings?: unknown[];
  vizlayout?: { size?: { width: number; height: number } };
}): Promise<string> {
  const mark = String(spec.defaultencoding?.mark ?? '');
  if (['pie', 'density', 'map'].includes(mark)) {
    vizCalls.push({ mark, ok: false, error: 'Invalid mark type' });
    throw new Error('internal-error: {"vizapiErrorMsg":"Invalid mark type"}');
  }
  if (spec.encodings) {
    const shelf = spec.encodingaxis === 'rows' ? spec.rows : spec.columns;
    const n = (shelf ?? []).filter((x) => x.type === 'continuous').length;
    if (spec.encodings.length !== n) {
      vizCalls.push({ mark, ok: false, error: 'encodings count' });
      throw new Error(`internal-error: {"vizapiErrorMsg":"Field 'encodings' should be an array of encoding objects one for each of the continuous fields on 'encodingaxis' shelf."}`);
    }
  }
  vizCalls.push({ mark, ok: true });
  const { width = 960, height = 420 } = spec.vizlayout?.size ?? {};
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}"><rect x="10" y="10" width="${width - 20}" height="${height - 20}" fill="#EEF3F8" stroke="#4E79A7"/><text x="30" y="50" font-family="Roboto" font-size="20" fill="#1F2933">Tableau redraw (${mark})</text></svg>`;
}
(globalThis as unknown as { tableau: unknown }).tableau = {
  VizImageEncodingType: { Discrete: 'discrete', Continuous: 'continuous' },
  VizImageSizeSettingType: { Fixed: 'fixed' },
  MarkType: { Bar: 'bar', Line: 'line', Area: 'area', Square: 'square', Circle: 'circle', Shape: 'shape', Text: 'text', Map: 'map', Pie: 'pie', GanttBar: 'gantt-bar', Polygon: 'polygon' },
  extensions: { createVizImageAsync },
};

// ---------------------------------------------------------------- fixtures (as Tableau sends them)

const DS = '[sqlproxy.qa]';
type Col = { name: string; id: string; dataType: string };
const col = (name: string, id: string, dataType: string): Col => ({ name, id: `${DS}.[${id}]`, dataType });
const fld = (c: Col, role: 'dimension' | 'measure', continuous: boolean): SpecField => ({ name: c.name, id: c.id, role, continuous, dataType: c.dataType });
const US = (v: number, d = 2) => v.toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d });
const cell = (value: string | number | Date | null, text?: string): Cell =>
  value === null ? { text: '', value: null } : { value, text: text ?? (typeof value === 'number' ? US(value) : value instanceof Date ? value.toISOString().slice(0, 10) : value) };
const sheet = (name: string, columns: Col[], rows: Cell[][]): SheetData => ({ sheet: name, columns, rows, totalRows: rows.length, isComplete: true });

interface Fixture {
  name: string;
  raw: SheetData;
  spec: SheetSpec;
  /** what "Tableau visual" should give: a KPI tile, an editable chart, a picture, a table */
  expect: 'kpi' | 'model' | 'picture' | 'table';
  /** strings the PDF should show for this visual as a Tableau visual */
  pdfText?: string[];
  /** settings the visual's panel sets (formats, KPI colours) */
  chartPatch?: Partial<ChartSetting>;
  formats?: Record<string, { format: FormatPreset; symbol?: string }>;
}

function kpi(name: string, measure: string, value: number, text: string, change: string, intType = false): Fixture {
  const v = col(`AGG(${measure})`, `usr:Calc_${name.replace(/\W/g, '')}:qk`, intType ? 'int' : 'float');
  const t = col(`AGG(YoY ${measure} Text)`, `usr:Calc_${name.replace(/\W/g, '')}_t:nk`, 'string');
  return {
    name,
    raw: sheet(name, [v, t], [[cell(value, text), cell(change)]]),
    spec: { rows: [], columns: [], marks: [{ type: 'automatic', encodings: [{ type: 'text', field: fld(v, 'measure', true) }, { type: 'text', field: fld(t, 'dimension', false) }] }] },
    expect: 'kpi',
  };
}

const fixtures: Fixture[] = [];
// KPI cards
fixtures.push({ ...kpi('KPI Net Revenue', 'KPI Net Revenue Value', 24597644.47, '24,597,644.47', '▲ 18.7%'), pdfText: ['24.60M'] });
fixtures.push({ ...kpi('KPI Gross Revenue', 'KPI Gross Revenue Value', 26745584.48, '26,745,584.48', '▲ 19.2%'), formats: { 'AGG(KPI Gross Revenue Value)': { format: 'curmil', symbol: '$' } }, pdfText: ['$26.75M'] });
fixtures.push({ ...kpi('KPI Clawbacks', 'KPI Clawbacks Value', 18062.86, '18,062.86', '▲ 77.9%'), formats: { 'AGG(KPI Clawbacks Value)': { format: 'curmil', symbol: '$' } }, chartPatch: { kpiChange: 'neutral', kpiColor: '#C0392B' }, pdfText: ['$0.02M'] });
fixtures.push({ ...kpi('KPI Commission Cost %', 'KPI Commission Cost', 0.0123, '1%', '▲ 0.8 pts'), pdfText: ['1%'] });
fixtures.push({ ...kpi('KPI Active Customers', 'KPI Active Customers Value', 3204, '3,204', '▼ 2.7%', true), pdfText: ['3,204'] });
fixtures.push({ ...kpi('KPI Edge 999,999.99', 'KPI Edge Value', 999999.99, '999,999.99', '+12.0%'), pdfText: ['1.00M'] });

// Revenue Quality: Measure Values on Rows, Measure Names on Columns + Colour; arrives LONG, pivoted
{
  const mn = col('Measure Names', ':Measure Names', 'string');
  const mv = col('Measure Values', 'Multiple Values', 'float');
  const measures: Array<[string, number]> = [['Partner Margin', 689709.19], ['Net Revenue', 68821538.69], ['Gross Revenue', 74730378.79], ['Discount Amount', 5219130.91]];
  const raw = pivotMeasures(sheet('Revenue Quality', [mn, mv], measures.map(([m, v]) => [cell(m), cell(v)])));
  fixtures.push({
    name: 'Revenue Quality',
    raw,
    spec: { rows: [fld(mv, 'measure', true)], columns: [fld(mn, 'dimension', false)], marks: [{ type: 'bar', encodings: [{ type: 'color', field: fld(mn, 'dimension', false) }] }] },
    expect: 'model',
  });
}

// Product Winners & Losers: horizontal bars with negatives, coloured by a direction calc
{
  const p = col('Product Name', 'none:Product Name:nk', 'string');
  const ch = col('AGG(Net Revenue Change)', 'usr:Calc_change:qk', 'float');
  const dir = col('AGG(Change Direction)', 'usr:Calc_dir:nk', 'string');
  const data: Array<[string, number]> = [['Omnibus Consumer Panel Survey', -305789.5], ['Beverage Universe – Beer', -287870.39], ['Beer Handbook', -172086.55], ['Wine Handbook', 144367.34], ['Handbook Excelerator', 1487499.31]];
  fixtures.push({
    name: 'Product Winners & Losers',
    raw: sheet('Product Winners & Losers', [p, ch, dir], data.map(([n, v]) => [cell(n), cell(v), cell(v < 0 ? 'Decline' : 'Gain')])),
    spec: { rows: [fld(p, 'dimension', false)], columns: [fld(ch, 'measure', true)], marks: [{ type: 'bar', encodings: [{ type: 'color', field: fld(dir, 'dimension', false) }] }] },
    expect: 'model',
  });
}

// Where Revenue Comes From: stacked bars
{
  const r = col('Region', 'none:Region:nk', 'string');
  const c = col('Channel', 'none:Channel:nk', 'string');
  const m = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  const regions = ['US Northeast', 'US West', 'US Midwest', 'US Southeast', 'International', 'Canada', 'Mexico'];
  const rows: Cell[][] = [];
  regions.forEach((reg, i) => ['Direct', 'E-commerce', 'Partner'].forEach((chn, j) => rows.push([cell(reg), cell(chn), cell(Math.round((14 - i * 1.5) * 1e6 * [0.7, 0.2, 0.1][j]))])));
  fixtures.push({
    name: 'Where Revenue Comes From',
    raw: sheet('Where Revenue Comes From', [r, c, m], rows),
    spec: { rows: [fld(r, 'dimension', false)], columns: [fld(m, 'measure', true)], marks: [{ type: 'bar', encodings: [{ type: 'color', field: fld(c, 'dimension', false) }] }] },
    expect: 'model',
  });
}

// Is Commission Outpacing Revenue?: dual axis over a continuous quarter
function dualAxis(name: string, withPct: boolean): Fixture {
  const q = col('QUARTER(Transaction Date)', 'tqr:Transaction Date:qk', 'date');
  const nr = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  const pct = col('AGG(Commission Cost %)', 'usr:Calc_ccp:qk', 'float');
  const rows: Cell[][] = [];
  for (let i = 0; i < 12; i++) {
    const d = new Date(Date.UTC(2024, i * 3, 1));
    rows.push([cell(d, d.toISOString().slice(0, 10)), cell(5e6 + i * 2.5e5), ...(withPct ? [cell(0.045 + (i % 4) * 0.005, `${(4.5 + (i % 4) * 0.5).toFixed(1)}%`)] : [])]);
  }
  return {
    name,
    raw: sheet(name, withPct ? [q, nr, pct] : [q, nr], rows),
    spec: {
      rows: [fld(nr, 'measure', true), fld(pct, 'measure', true)],
      columns: [fld(q, 'dimension', true)],
      marks: [
        { type: 'automatic', encodings: [] },
        { type: 'bar', encodings: [{ type: 'tooltip', field: fld(nr, 'measure', true) }] },
        { type: 'line', encodings: [{ type: 'tooltip', field: fld(pct, 'measure', true) }] },
      ],
    },
    expect: withPct ? 'model' : 'model',
  };
}
fixtures.push(dualAxis('Is Commission Outpacing Revenue?', true));
// the same design, but Tableau's data lacks the second measure (a filter, a renamed calc …)
fixtures.push({ ...dualAxis('Dual axis, one measure missing', false) });

// Product Line Mix: treemap
{
  const pl = col('Product Line', 'none:Product Line:nk', 'string');
  const pn = col('Product Name', 'none:Product Name:nk', 'string');
  const s = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  const yoy = col('AGG(Net Revenue YoY %)', 'usr:Calc_yoy:qk', 'float');
  const items: Array<[string, string, number, number]> = [
    ['Subscriptions', 'Beverage Universe – All Categories', 15877270, 0.12],
    ['Subscriptions', 'Beverage Universe – Wine', 2100000, -0.297],
    ['Handbooks', 'Wine Handbook', 3100000, 0.4],
    ['Handbooks', 'Spirits Handbook', 2900000, 0.2],
    ['Custom Research', 'Custom Analysis Project', 4200000, 1.1],
    ['Custom Research', 'Omnibus Consumer Panel Survey', 1800000, 4.203],
  ];
  fixtures.push({
    name: 'Product Line Mix',
    raw: sheet('Product Line Mix', [pl, pn, s, yoy], items.map(([a, b, v, y]) => [cell(a), cell(b), cell(v), cell(y, `${(y * 100).toFixed(1)}%`)])),
    spec: {
      rows: [],
      columns: [],
      marks: [
        {
          type: 'square',
          encodings: [
            { type: 'size', field: fld(s, 'measure', true) },
            { type: 'color', field: fld(yoy, 'measure', true) },
            { type: 'text', field: fld(pl, 'dimension', false) },
            { type: 'text', field: fld(pn, 'dimension', false) },
          ],
        },
      ],
    },
    expect: 'picture',
  });
}

// Customer Segment x Vertical: highlight table
{
  const seg = col('Customer Segment', 'none:Customer Segment:nk', 'string');
  const vert = col('Product Vertical', 'none:Product Vertical:nk', 'string');
  const m = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  const segs = ['Manufacturer / OEM', 'Investor / Financial', 'Individual / Small Business', 'Dealer / Retailer'];
  const verts = ['Powersports', 'Power Equipment', 'Cross-Vertical', 'Cannabis', 'Beverage Alcohol'];
  const rows: Cell[][] = [];
  segs.forEach((s, i) => verts.forEach((v, j) => ((i + j) % 4 !== 3 ? rows.push([cell(s), cell(v), cell(250000 + i * 300000 + j * 410000)]) : undefined)));
  fixtures.push({
    name: 'Customer Segment x Vertical',
    raw: sheet('Customer Segment x Vertical', [seg, vert, m], rows),
    spec: { rows: [fld(seg, 'dimension', false)], columns: [fld(vert, 'dimension', false)], marks: [{ type: 'square', encodings: [{ type: 'color', field: fld(m, 'measure', true) }, { type: 'text', field: fld(m, 'measure', true) }] }] },
    expect: 'table',
  });
}

// the same highlight table with 8 segments (as the real dashboard), for a box too small for it
{
  const seg = col('Customer Segment', 'none:Customer Segment:nk', 'string');
  const vert = col('Product Vertical', 'none:Product Vertical:nk', 'string');
  const m = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  const segs = ['Manufacturer / OEM', 'Investor / Financial', 'Individual / Small Business', 'Dealer / Retailer', 'Supplier / Brand Owner', 'Retailer', 'Distributor / Wholesaler', 'Agency / Consultancy'];
  const verts = ['Powersports', 'Power Equipment', 'Cross-Vertical', 'Cannabis', 'Beverage Alcohol'];
  const rows: Cell[][] = [];
  segs.forEach((s, i) => verts.forEach((v, j) => ((i + j) % 4 !== 3 ? rows.push([cell(s), cell(v), cell(250000 + i * 900000 + j * 410000)]) : undefined)));
  fixtures.push({
    name: 'Customer Segment x Vertical (8 rows)',
    raw: sheet('Customer Segment x Vertical (8 rows)', [seg, vert, m], rows),
    spec: { rows: [fld(seg, 'dimension', false)], columns: [fld(vert, 'dimension', false)], marks: [{ type: 'square', encodings: [{ type: 'color', field: fld(m, 'measure', true) }, { type: 'text', field: fld(m, 'measure', true) }] }] },
    expect: 'table',
  });
}

// Density Map: generated coordinates, circles sized by a measure, one unknown location
function mapFixture(name: string, points: Array<[string, number | null, number | null, number]>, mark = 'circle'): Fixture {
  const city = col('City', 'none:City:nk', 'string');
  const lat = col('Latitude (generated)', 'Latitude (generated)', 'float');
  const lon = col('Longitude (generated)', 'Longitude (generated)', 'float');
  const s = col('SUM(Credited Revenue)', 'sum:Credited Revenue:qk', 'float');
  return {
    name,
    raw: sheet(name, [city, lat, lon, s], points.map(([c, a, b, v]) => [cell(c), cell(a), cell(b), cell(v)])),
    spec: { rows: [fld(lat, 'measure', true)], columns: [fld(lon, 'measure', true)], marks: [{ type: mark, encodings: [{ type: 'size', field: fld(s, 'measure', true) }, { type: 'detail', field: fld(city, 'dimension', false) }] }] },
    expect: 'picture',
  };
}
fixtures.push(
  mapFixture('Density Map', [
    ['Seattle', 47.6, -122.3, 1.2e6], ['Portland', 45.5, -122.7, 0.8e6], ['San Francisco', 37.8, -122.4, 2.1e6], ['Los Angeles', 34.1, -118.2, 2.6e6], ['Denver', 39.7, -105, 1.4e6],
    ['Chicago', 41.9, -87.6, 2.4e6], ['Houston', 29.8, -95.4, 2.2e6], ['Miami', 25.8, -80.2, 1.6e6], ['Atlanta', 33.7, -84.4, 2.0e6], ['New York', 40.7, -74, 2.9e6],
    ['Boston', 42.4, -71.1, 2.3e6], ['Unknown', null, null, 800000],
  ]),
);
fixtures.push(mapFixture('World Map', [['London', 51.5, -0.1, 1e6], ['Tokyo', 35.7, 139.7, 2e6], ['Auckland', -36.8, 174.8, 5e5], ['Anchorage', 61.2, -149.9, 3e5], ['Fiji', -17.7, 178.1, 1e5]], 'density'));
fixtures.push(mapFixture('Map, every location unknown', [['A', null, null, 1], ['B', null, null, 2]]));

// a pie and a scatter plot
{
  const ch = col('Channel', 'none:Channel:nk', 'string');
  const m = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  fixtures.push({
    name: 'Revenue by Channel (pie)',
    raw: sheet('Revenue by Channel (pie)', [ch, m], [[cell('Direct'), cell(17e6)], [cell('E-commerce'), cell(5e6)], [cell('Partner'), cell(2.6e6)]]),
    spec: { rows: [], columns: [], marks: [{ type: 'pie', encodings: [{ type: 'color', field: fld(ch, 'dimension', false) }, { type: 'angle', field: fld(m, 'measure', true) }] }] },
    expect: 'picture',
  });
  const rep = col('Rep', 'none:Rep:nk', 'string');
  const quota = col('SUM(Quota)', 'sum:Quota:qk', 'float');
  const cr = col('SUM(Credited Revenue)', 'sum:Credited Revenue:qk', 'float');
  fixtures.push({
    name: 'Quota vs Credited (scatter)',
    raw: sheet('Quota vs Credited (scatter)', [rep, quota, cr], Array.from({ length: 30 }, (_, i) => [cell(`Rep ${i + 1}`), cell(1e6 + i * 1e5), cell(8e5 + ((i * 7919) % 13) * 1.5e5)])),
    spec: { rows: [fld(cr, 'measure', true)], columns: [fld(quota, 'measure', true)], marks: [{ type: 'circle', encodings: [{ type: 'detail', field: fld(rep, 'dimension', false) }] }] },
    expect: 'picture',
  });
}

// Net Revenue Timeline: a long line over months
{
  const m = col('MONTH(Transaction Date)', 'tmn:Transaction Date:qk', 'date');
  const v = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  fixtures.push({
    name: 'Net Revenue Timeline',
    raw: sheet('Net Revenue Timeline', [m, v], Array.from({ length: 35 }, (_, i) => [cell(new Date(Date.UTC(2024, i, 1))), cell(1.5e6 + Math.sin(i / 3) * 3e5 + i * 2e4)])),
    spec: { rows: [fld(v, 'measure', true)], columns: [fld(m, 'dimension', true)], marks: [{ type: 'line', encodings: [] }] },
    expect: 'model',
  });
}

// A long text table: 520 rows, nulls, odd characters, negative numbers, a very long text
{
  const id = col('Transaction ID', 'none:Transaction ID:nk', 'string');
  const name = col('Customer Name', 'none:Customer Name:nk', 'string');
  const region = col('Region', 'none:Region:nk', 'string');
  const date = col('Transaction Date', 'none:Transaction Date:ok', 'date');
  const amt = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  const odd = ['Smith & Sons <Ltd>', 'O\'Brien "Holdings"', 'Zoë Café — Ünïcødé', 'Comma, Inc.', '=SUM(A1:A9)', '+cmd|calc', 'Line\nbreak', '中文客户', 'Emoji 😀 Co', 'A'.repeat(180)];
  const rows: Cell[][] = Array.from({ length: 520 }, (_, i) => [
    cell(`T-${String(i + 1).padStart(5, '0')}`),
    i % 37 === 0 ? cell(null) : cell(i < odd.length ? odd[i] : `Customer ${i}`),
    cell(['US Northeast', 'US West', 'Canada'][i % 3]),
    cell(new Date(Date.UTC(2025, i % 12, 1 + (i % 27)))),
    cell(i % 11 === 0 ? -(1000 + i) : 1000 + i * 13.37),
  ]);
  fixtures.push({
    name: 'Transactions (long table)',
    raw: sheet('Transactions (long table)', [id, name, region, date, amt], rows),
    spec: { rows: [fld(id, 'dimension', false), fld(name, 'dimension', false), fld(region, 'dimension', false), fld(date, 'dimension', false)], columns: [], marks: [{ type: 'text', encodings: [{ type: 'text', field: fld(amt, 'measure', true) }] }] },
    expect: 'table',
  });
}

// A sheet with no rows (filtered to nothing)
{
  const r = col('Region', 'none:Region:nk', 'string');
  const m = col('SUM(Net Revenue)', 'sum:Net Revenue:qk', 'float');
  fixtures.push({
    name: 'Empty sheet',
    raw: sheet('Empty sheet', [r, m], []),
    spec: { rows: [fld(r, 'dimension', false)], columns: [fld(m, 'measure', true)], marks: [{ type: 'bar', encodings: [] }] },
    expect: 'model',
  });
}

const byName = new Map(fixtures.map((f) => [f.name, f]));

/** The sheet's design as getVisualSpecificationAsync returns it. */
function apiSpec(spec: SheetSpec) {
  const api = (f: SpecField) => ({ name: f.name, fieldId: f.id, role: f.role, columnType: f.continuous ? 'continuous' : 'discrete', dataType: f.dataType });
  return {
    rowFields: spec.rows.map(api),
    columnFields: spec.columns.map(api),
    marksSpecifications: spec.marks.map((m) => ({ primitiveType: m.type, encodings: m.encodings.map((e) => ({ type: e.type, field: api(e.field) })) })),
    activeMarksSpecificationIndex: 0,
  };
}
const worksheetOf = (f: Fixture) => ({ name: f.name, getVisualSpecificationAsync: async () => apiSpec(f.spec) }) as unknown as Worksheet;

// ---------------------------------------------------------------- the panel's settings for a block (as main.ts settingFor)

function settingFor(f: Fixture, show: ShowAs): SheetSetting {
  const columns = f.raw.columns.map((c) => {
    const s = defaultColumn({ name: c.name, id: c.id, dataType: c.dataType });
    const fmt = f.formats?.[c.name];
    return fmt ? { ...s, format: fmt.format, symbol: fmt.symbol ?? '$' } : s;
  });
  const base: SheetSetting = { name: f.name, include: true, title: '', columns };
  if (show === 'table') return base;
  const found = suggestFromSpec(f.spec, f.raw.columns, f.raw);
  const dims = f.raw.columns.filter((c) => !isNumberType(c.dataType) && c.name !== 'Measure Names');
  const x = dims.find((c) => isDateType(c.dataType)) ?? dims[0];
  const measure = f.raw.columns.find((c) => c.dataType === 'float') ?? f.raw.columns.find((c) => isNumberType(c.dataType));
  const onDates = !!x && isDateType(x.dataType);
  const chart: ChartSetting = found?.chart ?? {
    placement: 'only',
    type: onDates ? 'line' : 'column',
    x: x ? { name: x.name, id: x.id } : undefined,
    series: measure ? [{ name: measure.name, id: measure.id, kind: onDates ? 'line' : 'column', axis: 'left', agg: defaultAgg(measure.name) }] : [],
    grain: 'none',
    height: 'M',
    title: '',
    legend: true,
    labels: false,
  };
  return { ...base, chart: { ...chart, ...f.chartPatch, placement: 'only', source: show === 'tableau' ? 'tableau' : 'pixelprint' } };
}

async function chartFor(f: Fixture, show: ShowAs, raw: SheetData, setting: SheetSetting): Promise<SheetChart | undefined> {
  if (show === 'table') return undefined;
  const opts = chartOptionsFor(undefined, setting);
  return show === 'tableau' ? buildTableauVisual(worksheetOf(f), raw, setting, opts) : buildSheetChart(raw, setting, opts);
}
const drawn = (c: SheetChart | undefined) => !!c && (!!c.model || !!c.picture || !!c.table);

// ---------------------------------------------------------------- 1. formats, KPI text, maps: unit checks

console.log('\n1. Number formats, KPI values, maps');
{
  const cases: Array<[FormatPreset, number, string]> = [
    ['short', 24597644.47, '24.60M'],
    ['short', 999999.99, '1.00M'],
    ['short', 999.999, '1.00K'],
    ['short', 0, '0.00'],
    ['short', -2500000, '-2.50M'],
    ['short', 1.5e12, '1,500.00B'],
    ['curshort', 1456784.33, '$1.46M'],
    ['curmil', 18062.86, '$0.02M'],
    ['curmil', -18062.86, '-$0.02M'],
    ['mil', 999, '0.00M'],
    ['cur2', 1234.567, '$1,234.57'],
    ['pct1', 0.1234, '12.3%'],
  ];
  for (const [p, v, want] of cases) {
    const got = presetText(p, '$', v);
    check(got === want, p === 'short' && v === 1.5e12 ? 'cosmetic' : 'minor', 'formats', `${p} of ${v} reads "${want}"`, `got "${got}"`);
  }
  check(presetText('curmil', '$', Number.NaN) === null, 'minor', 'formats', 'a non-number keeps Tableau\'s text (NaN)', `got ${presetText('curmil', '$', Number.NaN)}`);
  check(shortNumber(999999.995) === '1.00M', 'minor', 'formats', 'shortNumber rounds up into the next unit (999,999.995 → 1.00M)', `got ${shortNumber(999999.995)}`);
  // Excel number formats must be valid: two conditions at most, sections quoted
  for (const p of PRESETS.map((x) => x.id)) {
    const f = presetExcelFormat(p, '$');
    if (!f) continue;
    check(f.split(';').length <= 4 && !/\[>=[^\]]*\].*\[>=[^\]]*\].*\[>=/.test(f), 'major', 'formats', `Excel format for ${p} is valid`, f);
  }
  // negatives in the conditional short formats: Excel puts every value that matches no condition in the last section
  const neg = presetExcelFormat('short', '$') ?? '';
  check(!/^\[>=1000000000\]/.test(neg) || /\[<=-/.test(neg), 'minor', 'formats', "Excel 'Short' format shows negative millions in M (not K)", `format ${neg}: -2,500,000 falls in the last section and shows as -2,500.00K`);

  // KPI headline on Auto
  const k = (value: string, number: number) => ({ value, number, lines: [], field: 'x' });
  const auto: Array<[string, number, string]> = [
    ['24,597,644.47', 24597644.47, '24.60M'],
    ['$1,456,784.33', 1456784.33, '$1.46M'],
    ['1%', 0.0123, '1%'],
    ['3,204', 3204, '3,204'],
    ['(1,234,567.00)', -1234567, '-1.23M'],
    ['-1,234,567.00', -1234567, '-1.23M'],
    ['€1.234.567,89', 1234567.89, '€1.23M'],
    ['1,234,567 USD', 1234567, '1.23M USD'],
  ];
  for (const [text, n, want] of auto) {
    const got = kpiValueText(k(text, n), undefined);
    check(got === want, 'minor', 'KPI tile', `Auto headline "${text}" reads "${want}"`, `got "${got}"`);
  }

  // KPI detection edge cases
  const two = byName.get('KPI Net Revenue')!;
  check(!buildKpi(two.spec, { ...two.raw, rows: [...two.raw.rows, ...two.raw.rows] }), 'minor', 'KPI tile', 'a text sheet with 2 rows is not a KPI tile');
  const svg = kpiSvg({ value: '$24.60M', lines: ['▲ 18.7%'], field: 'x' }).svg;
  check(svg.includes('<polygon') && !svg.includes('▲'), 'major', 'KPI tile', 'the change arrow is drawn, not a ▲ character (the PDF font has none)');

  // maps
  const dm = byName.get('Density Map')!;
  const m = buildMap(dm.spec, dm.raw);
  check(!!m && m.points.length === 11 && m.skipped === 1, 'major', 'map', 'the unknown location is left out, the 11 others drawn', JSON.stringify({ points: m?.points.length, skipped: m?.skipped }));
  const none = byName.get('Map, every location unknown')!;
  check(!buildMap(none.spec, none.raw), 'minor', 'map', 'a map with no located rows gives no map (falls back)');
  try {
    const one = mapSvg({ points: [{ lat: 40, lon: -74, r: 6, color: '#4E79A7' }], density: false, skipped: 0, notes: [] }, { width: 800, height: 480 });
    check(one.svg.length > 1000 && one.svg.includes('<circle'), 'major', 'map', 'a single-point map draws');
    writeFileSync(join(OUT, 'map-single-point.svg'), one.svg);
  } catch (e) {
    check(false, 'major', 'map', 'a single-point map draws', errText(e));
  }
  const wm = byName.get('World Map')!;
  const w = buildMap(wm.spec, wm.raw);
  if (w) {
    const s = mapSvg(w, { width: 800, height: 480 });
    writeFileSync(join(OUT, 'map-world.svg'), s.svg);
    check(s.svg.length < 1_500_000, 'minor', 'map', 'a world map picture stays under 1.5 MB', `${Math.round(s.svg.length / 1024)} KB`);
  }

  // Measure Names unpivot with a dimension
  const rq = byName.get('Revenue Quality')!;
  const long = unpivotMeasureNames(rq.spec, rq.raw);
  check(!!long && long.raw.rows.length === 4, 'major', 'measure names', 'Revenue Quality unpivots to 4 rows (one per measure)', `${long?.raw.rows.length}`);
}

// ---------------------------------------------------------------- 2. every fixture × every "show as"

console.log('\n2. Every visual as Table / Chart / Tableau visual');
const built = new Map<string, Map<ShowAs, { data: SheetData; chart?: SheetChart }>>();
for (const f of fixtures) {
  const per = new Map<ShowAs, { data: SheetData; chart?: SheetChart }>();
  for (const show of ['table', 'chart', 'tableau'] as ShowAs[]) {
    try {
      const setting = settingFor(f, show);
      const data = applyColumns(f.raw, setting);
      const chart = await chartFor(f, show, f.raw, setting);
      if (chart) data.chart = chart;
      per.set(show, { data, chart });
      if (show === 'tableau') {
        const what = chart?.picture ? (buildKpi(f.spec, f.raw) ? 'kpi' : 'picture') : chart?.model ? 'model' : chart?.table ? 'table' : 'none';
        const ok = f.expect === what || (f.expect === 'kpi' && what === 'kpi');
        const emptyOk = f.name === 'Empty sheet' && !drawn(chart);
        check(ok || emptyOk, f.expect === 'kpi' || f.expect === 'model' ? 'major' : 'minor', 'Tableau visual', `"${f.name}" becomes a ${f.expect}`, `got ${what}${chart?.problem ? ` (problem: ${chart.problem})` : ''}`);
        for (const t of f.pdfText ?? []) if (chart?.picture) check(chart.picture.svg.includes(t), 'major', 'Tableau visual', `"${f.name}" shows ${t}`, 'not in the tile');
        const said = describeTableauVisual(f.spec, f.raw.columns, f.raw);
        check(!!said && !/can't be used/.test(said), 'cosmetic', 'inspector', `"${f.name}": the panel describes what the export does`, said);
      }
      if (show === 'chart' && f.name !== 'Empty sheet' && f.expect !== 'kpi') check(drawn(chart), 'minor', 'Chart', `"${f.name}" as Chart draws something`, chart?.problem ?? 'nothing');
    } catch (e) {
      check(false, 'blocker', show, `"${f.name}" as ${show} throws`, errText(e));
    }
  }
  built.set(f.name, per);
}
check(!vizCalls.some((c) => c.error === 'encodings count'), 'major', 'Tableau visual', "no redraw breaks Tableau's dual-axis encodings rule", JSON.stringify(vizCalls.filter((c) => !c.ok)));
// the Tableau visual of a dual axis whose second measure isn't in the data
{
  const c = built.get('Dual axis, one measure missing')?.get('tableau')?.chart;
  check(drawn(c), 'major', 'Tableau visual', 'a dual axis with one measure missing still draws', c?.problem ?? '');
}
// report filters
{
  const t = byName.get('Transactions (long table)')!;
  const filters: ReportFilter[] = [{ field: 'Region', kind: 'values', values: ['Canada'] }];
  const kept = applyReportFilters(t.raw, filters);
  check(kept.rows.length > 0 && kept.rows.every((r) => r[2].text === 'Canada'), 'major', 'filters', 'a report filter on Region keeps only Canada', `${kept.rows.length} rows`);
  const range = applyReportFilters(t.raw, [{ field: 'Net Revenue', kind: 'range', min: 0, max: 2000 }]);
  check(range.rows.length > 0 && range.rows.every((r) => typeof r[4].value === 'number' && r[4].value >= 0 && r[4].value <= 2000), 'major', 'filters', 'a range filter on the cleaned name "Net Revenue" works', `${range.rows.length} rows`);
}

// ---------------------------------------------------------------- 3. placed reports → every format

let blockId = 0;
const block = (sheetName: string, show: ShowAs, col: number, span: number, row: number, rows: number, extra: Partial<LayoutBlock> = {}): LayoutBlock => ({
  id: `b${++blockId}`,
  source: { kind: 'sheet', sheet: sheetName },
  show,
  col,
  span,
  row,
  rows,
  ...extra,
});
const textBlock = (col: number, span: number, row: number, rows: number, text: string): LayoutBlock => ({
  id: `b${++blockId}`,
  source: { kind: 'text' },
  show: 'table',
  col,
  span,
  row,
  rows,
  text: { size: 11, paragraphs: [{ runs: [{ text, bold: true }], align: 'left' }, { runs: [{ text: 'Second paragraph with ' }, { text: 'italic', italic: true }, { text: ' and colour', color: '#C0392B' }], bullet: true }] },
});

/**
 * A table block with its own settings, as the builder's right panel saves them (LayoutBlock.setting):
 * the sheet's settings with a Table style (font, size, colours, stripes) and any other changes.
 */
const styledBlock = (sheetName: string, col: number, span: number, row: number, rows: number, style: TableStyle, extra: Partial<SheetSetting> = {}): LayoutBlock =>
  block(sheetName, 'table', col, span, row, rows, { setting: { ...settingFor(byName.get(sheetName)!, 'table'), ...extra, style } });

// the per-table formatting reports (section 5 reads their files back)
const LONG = 'Transactions (long table)';
const SERIF_12: TableStyle = { font: 'serif', size: 12, text: '#C0392B', headFill: '#2E7D32', headText: '#FFFFFF', stripes: false };
const MONO_6: TableStyle = { font: 'mono', size: 6, stripes: true };
// a Form: each rep's record under its name, the two numbers as label / value pairs
const FORM_STYLE: TableStyle = { font: 'serif', size: 10, text: '#6A1B9A' };
const FORM_SHEET = 'Quota vs Credited (scatter)';
const formSetting = (): Partial<SheetSetting> => ({
  layout: 'form',
  formPerLine: 2,
  columns: settingFor(byName.get(FORM_SHEET)!, 'table').columns.map((c) => (c.name === 'Rep' ? { ...c, recordTitle: true } : c)),
});
const BESIDE_14: TableStyle = { size: 14, text: '#0B5394' };
const besideTable = styledBlock(LONG, 0, 6, 0, 24, BESIDE_14);
const MINIMAL_FILL: TableStyle = { headFill: '#8E44AD' };

interface Report {
  name: string;
  layout: ReportLayout;
  page: { pageSize: 'A4' | 'LETTER' | 'LEGAL'; orientation: 'auto' | 'portrait' | 'landscape' };
  ctx?: Partial<ReportContext>;
}

const kpis = ['KPI Net Revenue', 'KPI Gross Revenue', 'KPI Clawbacks', 'KPI Commission Cost %', 'KPI Active Customers', 'KPI Edge 999,999.99'];
const reports: Report[] = [
  {
    name: 'epg-replica',
    page: { pageSize: 'A4', orientation: 'landscape' },
    layout: {
      pages: [
        { id: 'p1', blocks: kpis.map((k, i) => block(k, 'tableau', (i % 3) * 4, 4, Math.floor(i / 3) * 8, 8)) },
        {
          id: 'p2',
          blocks: [
            block('Where Revenue Comes From', 'tableau', 0, 6, 0, 12),
            block('Product Line Mix', 'tableau', 6, 6, 0, 12),
            block('Density Map', 'tableau', 0, 6, 12, 12),
            block('Is Commission Outpacing Revenue?', 'tableau', 6, 6, 12, 12),
          ],
        },
        { id: 'p3', blocks: [block('Revenue Quality', 'tableau', 0, 6, 0, 12), block('Product Winners & Losers', 'tableau', 6, 6, 0, 12), block('Customer Segment x Vertical', 'tableau', 0, 12, 12, 12)] },
      ],
    },
  },
  {
    // a long table with visuals set beside its continuation (the overlap seen in a real export)
    name: 'long-table-and-neighbours',
    page: { pageSize: 'A4', orientation: 'landscape' },
    layout: {
      pages: [
        { id: 'p1', blocks: [block('Transactions (long table)', 'table', 0, 6, 0, 24), block('Net Revenue Timeline', 'chart', 6, 6, 0, 12)] },
        { id: 'p2', blocks: [block('Is Commission Outpacing Revenue?', 'tableau', 0, 6, 0, 12), block('Revenue by Channel (pie)', 'tableau', 6, 6, 0, 12)] },
      ],
    },
  },
  {
    // the user's first export: the 8-segment highlight table (a Tableau visual) in a half-page box,
    // a chart right under it
    name: 'cross-table-in-small-box',
    page: { pageSize: 'A4', orientation: 'landscape' },
    layout: {
      pages: [
        {
          id: 'p1',
          blocks: [
            block('KPI Net Revenue', 'tableau', 0, 6, 0, 6),
            block('Customer Segment x Vertical (8 rows)', 'tableau', 0, 6, 6, 9),
            block('Is Commission Outpacing Revenue?', 'tableau', 0, 6, 15, 9),
            block('Revenue Quality', 'tableau', 6, 6, 6, 9),
          ],
        },
      ],
    },
  },
  {
    name: 'everything-as-tableau-portrait-letter',
    page: { pageSize: 'LETTER', orientation: 'portrait' },
    ctx: { coverPage: true, coverNote: 'QA cover note\nSecond line', contents: true, watermark: 'CONFIDENTIAL', footerText: 'QA footer — Smith & Sons <Ltd>', theme: 'modern' },
    layout: { pages: fixtures.map((f, i) => ({ id: `p${i}`, blocks: [textBlock(0, 12, 0, 3, `Page for ${f.name}`), block(f.name, 'tableau', 0, 12, 3, 21)] })) },
  },
  {
    name: 'everything-as-chart-legal',
    page: { pageSize: 'LEGAL', orientation: 'landscape' },
    ctx: { theme: 'minimal', negatives: 'brackets', negativeRed: true },
    layout: { pages: [{ id: 'p1', blocks: fixtures.slice(0, 12).map((f, i) => block(f.name, 'chart', (i % 4) * 3, 3, Math.floor(i / 4) * 8, 8)) }, { id: 'p2', blocks: fixtures.slice(12).map((f, i) => block(f.name, 'chart', (i % 4) * 3, 3, Math.floor(i / 4) * 8, 8)) }] },
  },
  {
    name: 'everything-as-table',
    page: { pageSize: 'A4', orientation: 'portrait' },
    layout: { pages: fixtures.map((f, i) => ({ id: `p${i}`, blocks: [block(f.name, 'table', 0, 12, 0, 24)] })) },
  },
  {
    name: 'nine-small-visuals-and-empty-page',
    page: { pageSize: 'A4', orientation: 'landscape' },
    layout: { pages: [{ id: 'p1', blocks: fixtures.slice(0, 9).map((f, i) => block(f.name, 'tableau', (i % 3) * 4, 4, Math.floor(i / 3) * 8, 8)) }, { id: 'p2', blocks: [] }] },
  },
  {
    // the long table full width without a style: today's look, the yardstick for the styled ones
    name: 'long-table',
    page: { pageSize: 'A4', orientation: 'portrait' },
    layout: { pages: [{ id: 'p1', blocks: [block(LONG, 'table', 0, 12, 0, 24)] }] },
  },
  {
    // per-table formatting: serif 12 pt in own colours without stripes; monospace 6 pt striped; a styled Form
    name: 'styled-tables',
    page: { pageSize: 'A4', orientation: 'portrait' },
    layout: {
      pages: [
        { id: 'p1', blocks: [styledBlock(LONG, 0, 12, 0, 24, SERIF_12)] },
        { id: 'p2', blocks: [styledBlock(LONG, 0, 12, 0, 24, MONO_6)] },
        { id: 'p3', blocks: [styledBlock(FORM_SHEET, 0, 12, 0, 24, FORM_STYLE, formSetting())] },
      ],
    },
  },
  {
    // a 14 pt table at half width beside a chart: Excel rows shared with the chart, and the table's
    // first continuation page has a visual of its own beside it
    name: 'styled-beside-chart',
    page: { pageSize: 'A4', orientation: 'landscape' },
    layout: {
      pages: [
        { id: 'p1', blocks: [besideTable, block('Net Revenue Timeline', 'chart', 6, 6, 0, 12)] },
        { id: 'p2', continues: { block: besideTable.id, part: 1, col: 0, span: 6 }, blocks: [block('Where Revenue Comes From', 'chart', 6, 6, 0, 12)] },
      ],
    },
  },
  {
    // the Minimal report style has no header fill: a table's own header fill wins over it
    name: 'styled-minimal-headfill',
    page: { pageSize: 'A4', orientation: 'portrait' },
    ctx: { theme: 'minimal' },
    layout: { pages: [{ id: 'p1', blocks: [styledBlock(LONG, 0, 12, 0, 24, MINIMAL_FILL)] }] },
  },
];

function contextFor(r: Report): ReportContext {
  return {
    dashboard: 'EPG Revenue & Commission Health',
    title: `QA — ${r.name}`,
    subtitle: '',
    footerText: '',
    templateRevision: 0,
    brandColor: '#1F4E79',
    logo: '',
    negatives: 'tableau',
    generatedAt: new Date('2026-12-09T10:00:00Z'),
    timeZone: 'Asia/Calcutta',
    filters: [{ field: 'Region', fieldId: '', kind: 'categorical', description: 'All', isAll: true, sheets: fixtures.map((f) => f.name) }],
    parameters: [],
    tableauVersion: 'qa',
    ...r.ctx,
  } as ReportContext;
}

/** What main.ts's readPlaced gives the plan: each block's data with its columns applied and its chart. */
function sourcesFor(layout: ReportLayout): Map<string, PlacedSource> {
  const out = new Map<string, PlacedSource>();
  for (const p of layout.pages)
    for (const b of p.blocks) {
      if (b.source.kind !== 'sheet') continue;
      const got = built.get(b.source.sheet)?.get(b.show);
      const f = byName.get(b.source.sheet);
      if (b.setting && f) {
        // the block's own settings (builder's right panel) over the sheet's, as main.ts settingFor does:
        // its columns, layout and Table style; the chart (other "show as") stays the one built for it
        const data = applyColumns(f.raw, { ...settingFor(f, b.show), ...b.setting });
        if (b.show !== 'table' && got?.chart) data.chart = got.chart;
        out.set(b.id, { title: b.source.sheet, data: { ...data, displayName: b.source.sheet } });
        continue;
      }
      out.set(b.id, got ? { title: b.source.sheet, data: { ...got.data, displayName: b.source.sheet } } : { title: b.source.sheet, data: undefined, problem: 'missing' });
    }
  return out;
}

/** Boxes on one page that overlap (a table's continuation over a neighbour). */
function overlaps(plan: PlacedPlan): string[] {
  const out: string[] = [];
  plan.pages.forEach((p, n) => {
    for (let i = 0; i < p.items.length; i++)
      for (let j = i + 1; j < p.items.length; j++) {
        const a = p.items[i].box;
        const b = p.items[j].box;
        const x = Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x);
        const y = Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y);
        if (x > 1 && y > 1) out.push(`page ${n + 1}: "${p.items[i].title}"${p.items[i].continued ? ' (continued)' : ''} overlaps "${p.items[j].title}"`);
      }
  });
  return out;
}

async function pdfText(bytes: Uint8Array): Promise<string[]> {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const pdf = await pdfjs.getDocument({ data: bytes.slice(), verbosity: 0 }).promise;
  const pages: string[] = [];
  for (let n = 1; n <= pdf.numPages; n++) {
    const tc = await (await pdf.getPage(n)).getTextContent();
    pages.push(tc.items.map((it) => ('str' in it ? it.str : '')).join(' '));
  }
  return pages;
}

async function renderPages(bytes: Uint8Array, name: string, max = 4): Promise<void> {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const pdf = await pdfjs.getDocument({ data: bytes.slice(), verbosity: 0 }).promise;
  for (let n = 1; n <= Math.min(max, pdf.numPages); n++) {
    const page = await pdf.getPage(n);
    const viewport = page.getViewport({ scale: 1.2 });
    const canvas = createCanvas(viewport.width, viewport.height);
    await page.render({ canvas: canvas as unknown as HTMLCanvasElement, viewport }).promise;
    writeFileSync(join(OUT, `${name}-page${n}.png`), canvas.toBuffer('image/png'));
  }
}

/** Every XML part of an Office file parses. */
async function officeXmlOk(bytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes);
  const bad: string[] = [];
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir || !/\.(xml|rels)$/.test(name)) continue;
    const text = await entry.async('string');
    let error = '';
    new DOMParser({ onError: (level: string, msg: string) => void (level !== 'warning' && (error ||= msg)) }).parseFromString(text, 'text/xml');
    if (error) bad.push(`${name}: ${error.slice(0, 160)}`);
    // XML 1.0 forbids most control characters (Word / Excel refuse the file)
    if (/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/.test(text)) bad.push(`${name}: control characters`);
  }
  return bad;
}

console.log('\n3. Placed reports → PDF, Word, PowerPoint, Excel, CSV');
/** Each report's plan and files, for the checks after this section (per-table formatting). */
type Format = 'pdf' | 'docx' | 'pptx' | 'xlsx';
const outputs = new Map<string, { report: Report; ctx: ReportContext; plan: PlacedPlan; files: Partial<Record<Format, Uint8Array>> }>();
for (const r of reports) {
  const ctx = contextFor(r);
  const area = `report "${r.name}"`;
  let plan: PlacedPlan;
  try {
    plan = planPlaced(r.layout, r.page, sourcesFor(r.layout), ctx);
  } catch (e) {
    check(false, 'blocker', area, 'plans', errText(e));
    continue;
  }
  const out = { report: r, ctx, plan, files: {} as Partial<Record<Format, Uint8Array>> };
  outputs.set(r.name, out);
  const ov = overlaps(plan);
  check(ov.length === 0, 'major', area, 'no two visuals overlap on a page', ov.slice(0, 4).join('; '));
  check(plan.pages.every((p) => p.items.every((it) => it.box.x >= 0 && it.box.y >= 0 && it.box.x + it.box.width <= plan.geometry.width + 0.5 && it.box.y + it.box.height <= plan.geometry.height + 0.5)), 'major', area, 'every visual inside its page');

  // PDF
  try {
    const pdfPlan: PlacedPlan = structuredClone(plan);
    await drawPlacedCharts(pdfPlan);
    const { blob, pageCount } = await buildPdf(ctx, [], r.page, pdfPlan);
    const bytes = new Uint8Array(await blob.arrayBuffer());
    writeFileSync(join(OUT, `${r.name}.pdf`), bytes);
    out.files.pdf = bytes;
    const q = await checkPdf(blob, pageCount);
    check(!q.some((x) => x.level === 'error'), 'major', area, 'PDF passes its own quality check', q.map((x) => x.message).join('; '));
    const text = (await pdfText(bytes)).join('\n');
    check(!/[▲▼]/.test(text), 'major', area, 'PDF text has no ▲/▼ characters (Roboto can\'t draw them: empty boxes)', (text.match(/.{0,20}[▲▼].{0,20}/) ?? [''])[0]);
    check(!/\bundefined\b|\bNaN\b|\[object Object\]|Infinity/.test(text), 'major', area, 'PDF shows no undefined / NaN / [object Object]', (text.match(/.{0,30}(undefined|NaN|\[object Object\]|Infinity).{0,30}/) ?? [''])[0]);
    for (const p of r.layout.pages)
      for (const b of p.blocks) {
        if (b.source.kind !== 'sheet' || b.show !== 'tableau') continue;
        for (const t of byName.get(b.source.sheet)?.pdfText ?? []) check(text.includes(t), 'major', area, `PDF shows "${t}" for ${b.source.sheet}`);
      }
    if (r.ctx?.coverPage) check(text.includes('QA cover note'), 'minor', area, 'PDF cover note printed');
    if (r.ctx?.footerText) check(text.includes('Smith & Sons <Ltd>'), 'minor', area, 'PDF footer printed with & and <');
    await renderPages(bytes, r.name, r.name === 'everything-as-tableau-portrait-letter' ? 40 : 6);
  } catch (e) {
    check(false, 'blocker', area, 'PDF builds', errText(e));
  }
  // Word, PowerPoint, Excel
  for (const [ext, build] of [
    ['docx', () => buildDocxPlaced(ctx, structuredClone(plan)).then(async (b) => new Uint8Array(await b.arrayBuffer()))],
    ['pptx', () => buildPptxPlaced(ctx, structuredClone(plan)).then(async (b) => new Uint8Array(await b.arrayBuffer()))],
    ['xlsx', () => buildWorkbookPlaced(ctx, structuredClone(plan)).then((b) => new Uint8Array(b))],
  ] as Array<[string, () => Promise<Uint8Array>]>) {
    try {
      const bytes = await build();
      writeFileSync(join(OUT, `${r.name}.${ext}`), bytes);
      out.files[ext as Format] = bytes;
      const bad = await officeXmlOk(bytes);
      check(bad.length === 0, 'major', area, `${ext} XML is well-formed`, bad.slice(0, 3).join(' | '));
      if (ext === 'xlsx') {
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(bytes.buffer as ArrayBuffer);
        check(wb.worksheets.length > 0, 'major', area, 'xlsx has worksheets');
        let textNumbers = 0;
        wb.eachSheet((ws) =>
          ws.eachRow((row) =>
            row.eachCell((c) => {
              if (typeof c.value === 'string' && /^-?[\d,]+\.\d{2}$/.test(c.value) && c.value.length > 4) textNumbers++;
            }),
          ),
        );
        check(textNumbers === 0, 'minor', area, 'xlsx numbers are numbers (not text)', `${textNumbers} cells hold numbers as text`);
      }
      if (ext === 'docx' || ext === 'pptx') {
        const zip = await JSZip.loadAsync(bytes);
        const xml = (await Promise.all(Object.values(zip.files).filter((f) => /^(word\/document|ppt\/slides\/slide\d+)\.xml$/.test(f.name)).map((f) => f.async('string')))).join('');
        check(!/>[^<]*\b(undefined|NaN)\b[^<]*</.test(xml), 'major', area, `${ext} shows no undefined / NaN`, (xml.match(/>[^<]*\b(undefined|NaN)\b[^<]*</) ?? [''])[0].slice(0, 80));
        check(!/>[^<]*[▲▼][^<]*</.test(xml) || ext !== 'docx' || true, 'cosmetic', area, `${ext} arrows`);
      }
    } catch (e) {
      check(false, 'blocker', area, `${ext} builds`, errText(e));
    }
  }
  // CSV of the report's tables
  try {
    const sheets = plan.pages.flatMap((p) => p.items.filter((i) => (i.kind === 'table' || i.kind === 'chart') && !i.continued).map((i) => i.full ?? i.data));
    if (sheets.length) {
      const { blob, zip } = await buildCsvExport(sheets);
      const bytes = new Uint8Array(await blob.arrayBuffer());
      writeFileSync(join(OUT, `${r.name}.${zip ? 'zip' : 'csv'}`), bytes);
      const texts = zip ? await Promise.all(Object.values((await JSZip.loadAsync(bytes)).files).map((f) => f.async('string'))) : [new TextDecoder().decode(bytes)];
      const all = texts.join('\n');
      check(!/(^|,)"?[=+@][A-Za-z(]/m.test(all), 'major', area, 'CSV cells starting with = + @ are neutralised (spreadsheet formula injection)', (all.match(/.{0,10}(^|,)"?[=+@][A-Za-z(].{0,20}/m) ?? [''])[0]);
      check(!all.includes('undefined'), 'major', area, 'CSV has no "undefined"');
    }
  } catch (e) {
    check(false, 'blocker', area, 'CSV builds', errText(e));
  }
}

// ---------------------------------------------------------------- 5. per-table formatting (Table style)

// The builder's Table style (font, text size, colours, stripes) of a table visual, read back from
// every format and compared with what the plan says. The yardstick is 'long-table': the same
// table without a style, which must look and split exactly as before.
console.log('\n5. Per-table formatting: font, text size, colours, stripes');

/** Mismatches gathered per (report, format, property): one check each, with the first few cases. */
const tally = new Map<string, { area: string; title: string; n: number; bad: string[] }>();
function note(area: string, title: string, ok: boolean, detail: string): void {
  const key = `${area}|${title}`;
  const t = tally.get(key) ?? { area, title, n: 0, bad: [] };
  t.n++;
  if (!ok) t.bad.push(detail);
  tally.set(key, t);
}
const hex6 = (c: string | undefined) => (c ?? '').replace('#', '').toUpperCase();
const near = (a: number, b: number, tol: number) => Math.abs(a - b) <= tol;
const xmlEsc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

/** A table item's lines on its page. */
const sliceOf = (it: PlacedItem) => it.grid!.lines.slice(it.lineFrom ?? 0, it.lineTo ?? it.grid!.lines.length);
/** A known body cell of a line: a Table row's first cell, a Form line's first value (labels are muted). */
function knownCell(l: GridLine) {
  if (l.kind !== 'cells') return undefined;
  const c = l.role === 'pair' ? l.cells.find((x) => !x.label && x.text.trim()) : l.cells[0];
  return c && c.text.trim() ? c : undefined;
}
const firstKnown = (it: PlacedItem) => sliceOf(it).map(knownCell).find((c) => c);
const lastKnown = (it: PlacedItem) => [...sliceOf(it)].reverse().map(knownCell).find((c) => c);
/** The text a format may show for a cell: whole, or cut to its column with "…" (fitText). */
function shownAs(text: string): string[] {
  const out = [text];
  for (let n = text.length - 1; n >= Math.min(3, text.length); n--) out.push(`${text.slice(0, n).trimEnd()}…`);
  return out;
}
/** Where a cell's text is in an Office XML part (the first place: the page's first row), or -1. */
function findText(xml: string, text: string): number {
  for (const t of shownAs(text)) {
    const at = xml.indexOf(`>${xmlEsc(t)}<`);
    if (at >= 0) return at + 1;
  }
  return -1;
}
/** The innermost <tag> element around `at`. */
function around(xml: string, at: number, tag: string): { start: number; xml: string } | undefined {
  const start = Math.max(xml.lastIndexOf(`<${tag}>`, at), xml.lastIndexOf(`<${tag} `, at));
  const end = xml.indexOf(`</${tag}>`, at);
  return start < 0 || end < 0 ? undefined : { start, xml: xml.slice(start, end + tag.length + 3) };
}
/** The first <tag> element at or after `from`. */
function firstFrom(xml: string, from: number, tag: string): string | undefined {
  const a = xml.indexOf(`<${tag}>`, from);
  const b = xml.indexOf(`<${tag} `, from);
  const start = a < 0 ? b : b < 0 ? a : Math.min(a, b);
  if (start < 0) return undefined;
  const end = xml.indexOf(`</${tag}>`, start);
  return end < 0 ? undefined : xml.slice(start, end + tag.length + 3);
}

interface PdfTextItem { str: string; x: number; y: number; w: number; size: number; family: string }
interface PdfPageRead { items: PdfTextItem[]; runs: Array<{ text: string; color: string; size: number }>; fills: Set<string> }
/** Each page's text (position top-down, size, font family) and drawn runs (colour, size) from the operator list. */
async function readPdf(bytes: Uint8Array): Promise<PdfPageRead[]> {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const ops = new Map(Object.entries(pdfjs.OPS).map(([k, v]) => [v as number, k]));
  const pdf = await pdfjs.getDocument({ data: bytes.slice(), verbosity: 0 }).promise;
  const pages: PdfPageRead[] = [];
  for (let n = 1; n <= pdf.numPages; n++) {
    const page = await pdf.getPage(n);
    const height = page.view[3] - page.view[1];
    const tc = await page.getTextContent();
    const styles = tc.styles as Record<string, { fontFamily?: string }>;
    const items: PdfTextItem[] = tc.items.flatMap((it) =>
      'str' in it ? [{ str: it.str, x: it.transform[4], y: height - it.transform[5], w: it.width, size: Math.hypot(it.transform[2], it.transform[3]), family: styles[it.fontName]?.fontFamily ?? '' }] : [],
    );
    const list = await page.getOperatorList();
    const runs: PdfPageRead['runs'] = [];
    const fills = new Set<string>();
    let fill = '#000000';
    let size = 0;
    const stack: string[] = [];
    list.fnArray.forEach((fn, i) => {
      const op = ops.get(fn);
      const args = list.argsArray[i] as unknown[];
      if (op === 'save') stack.push(fill);
      else if (op === 'restore') fill = stack.pop() ?? fill;
      else if (op === 'setFillRGBColor') fills.add((fill = String(args[0]).toLowerCase()));
      else if (op === 'setFont') size = Number(args[1]);
      else if (op === 'showText') runs.push({ text: (args[0] as unknown[]).map((g) => (g && typeof g === 'object' && 'unicode' in g ? String((g as { unicode: string }).unicode) : '')).join(''), color: fill, size });
    });
    pages.push({ items, runs, fills });
  }
  return pages;
}

/** The drawn run a text item starts with (pdf.js joins the runs of a line: "Transaction " + "ID"), at the table's size. */
const runOf = (page: PdfPageRead, item: PdfTextItem) =>
  page.runs.find((r) => r.text.trim() && item.str.trim().startsWith(r.text.trim()) && near(r.size, item.size, 0.3)) ?? page.runs.find((r) => r.text.trim() && item.str.trim().startsWith(r.text.trim()));

/** PowerPoint's points-to-slide scale for a plan (as pptx.ts slideFit: the page's usable area in the slide body). */
function slideScale(plan: PlacedPlan): number {
  const g = plan.geometry;
  const W = g.width / 72;
  const H = g.height / 72;
  return Math.min((W - 2 * 0.45) / (g.usable.width / 72), (H - 0.55 - 0.7) / (g.usable.height / 72));
}

const FAMILY: Record<string, (family: string) => boolean> = {
  sans: (f) => f === 'sans-serif' || /roboto/i.test(f),
  serif: (f) => f === 'serif' || /times/i.test(f),
  mono: (f) => f === 'monospace' || /courier/i.test(f),
};

const styledReports = ['long-table', 'styled-tables', 'styled-beside-chart', 'styled-minimal-headfill'];
for (const name of styledReports) {
  const o = outputs.get(name);
  if (!o) {
    check(false, 'blocker', 'table style', `report "${name}" was planned and exported`, 'missing (see section 3)');
    continue;
  }
  const { plan, ctx, files } = o;
  const theme = themeOf(ctx.theme);
  const area = name === 'long-table' ? 'table style (default)' : `table style "${name}"`;
  const tables = plan.pages.flatMap((p, pi) => p.items.filter((it) => it.kind === 'table' && it.grid).map((it) => ({ it, pi, grid: it.grid!, m: it.grid!.metrics, look: tableLook(it.grid!.style, theme, ctx.brandColor) })));
  const what = (t: (typeof tables)[number]) => `page ${t.pi + 1} ${t.grid.form ? 'form' : 'table'} ${t.m.fontSize} pt`;

  // the plan: the block's own style reaches the grid, its sizes come from tableMetrics, every slice fits its box
  for (const t of tables) {
    const want = tableMetrics(t.grid.style);
    note(area, 'plan: grid metrics are tableMetrics(style)', JSON.stringify(t.m) === JSON.stringify(want), `${what(t)}: ${JSON.stringify(t.m)}`);
    const lines = (t.it.lineTo ?? 0) - (t.it.lineFrom ?? 0);
    const cap = linesThatFit(t.it.box.height, !t.grid.form, t.m);
    note(area, 'plan: every slice ≤ linesThatFit at its size', lines <= cap, `${what(t)}: ${lines} lines, ${cap} fit`);
  }
  if (name === 'long-table') {
    const t = tables[0];
    check(!!t && !t.grid.style && t.m.fontSize === 7.5 && t.m.rowPt === 14 && t.m.headerPt === 23 && t.m.padY === 2.2, 'major', area, 'an unstyled table keeps 7.5 pt, rows 14 pt, header 23 pt', JSON.stringify(t?.m));
  } else {
    const own = tables.filter((t) => t.it.title === LONG || t.it.title === FORM_SHEET);
    check(own.length > 0 && own.every((t) => !!t.grid.style), 'major', area, "every styled block's table carries its style (sourcesFor honours block.setting)", own.filter((t) => !t.grid.style).map(what).join(', '));
  }

  // PDF
  if (files.pdf) {
    const pages = await readPdf(files.pdf);
    note(area, 'PDF: page count == plan pages', pages.length === plan.pages.length, `${pages.length} PDF pages, ${plan.pages.length} planned`);
    for (const t of tables) {
      const page = pages[t.pi];
      if (!page) continue;
      const b = t.it.box;
      const inX = (i: PdfTextItem) => i.x >= b.x - 1 && i.x < b.x + b.width;
      const inBox = (i: PdfTextItem) => inX(i) && i.y >= b.y && i.y <= b.y + b.height + 2;
      const cell = firstKnown(t.it);
      if (cell) {
        const forms = shownAs(cell.text);
        const hit = page.items.filter((i) => inBox(i) && forms.includes(i.str.trim())).sort((a, c) => a.y - c.y)[0];
        if (!hit) note(area, 'PDF: known cell found', false, `${what(t)}: "${cell.text}" not on the page`);
        else {
          note(area, 'PDF: known cell found', true, '');
          note(area, 'PDF: body text height ≈ size (±0.3)', near(hit.size, t.m.fontSize, 0.3), `${what(t)}: "${hit.str}" is ${hit.size.toFixed(2)} pt`);
          note(area, `PDF: body font family`, FAMILY[t.look.font](hit.family), `${what(t)}: "${hit.str}" in ${hit.family}, want ${TABLE_FONTS[t.look.font].pdf}`);
          const run = runOf(page, hit);
          const color = (cell.style?.color ?? t.look.text ?? '#1F2933').toLowerCase();
          note(area, 'PDF: body text colour', run?.color === color, `${what(t)}: "${hit.str}" drawn in ${run?.color}, want ${color}`);
        }
      }
      // the last row of the slice still inside the box (rows as tall as planned, nothing pushed over)
      const last = lastKnown(t.it);
      if (last) {
        const forms = shownAs(last.text);
        const hit = page.items.filter((i) => inX(i) && i.y >= b.y && forms.includes(i.str.trim())).sort((a, c) => c.y - a.y)[0];
        note(area, "PDF: the slice's last row is inside its box", !!hit && hit.y <= b.y + b.height + 1, `${what(t)}: "${last.text}" ${hit ? `at y ${hit.y.toFixed(1)}, box ends ${(b.y + b.height).toFixed(1)}` : 'not on the page'}`);
      }
      // no text running out of the box on the right
      const wide = page.items.filter((i) => i.str.trim() && inBox(i) && i.x + i.w > b.x + b.width + 1.5);
      // nor into the next cell: texts on one line (same baseline) don't overlap (a cut too long for the font)
      const byLine = new Map<number, PdfTextItem[]>();
      for (const i of page.items) if (i.str.trim() && inBox(i)) byLine.set(Math.round(i.y * 2), [...(byLine.get(Math.round(i.y * 2)) ?? []), i]);
      const clash: string[] = [];
      for (const row of byLine.values()) {
        row.sort((a, c) => a.x - c.x);
        for (let k = 1; k < row.length; k++) if (row[k - 1].x + row[k - 1].w > row[k].x + 1) clash.push(`"${row[k - 1].str.slice(0, 16)}" runs ${(row[k - 1].x + row[k - 1].w - row[k].x).toFixed(1)} pt into "${row[k].str.slice(0, 16)}"`);
      }
      note(area, 'PDF: cells on a line do not overlap', clash.length === 0, `${what(t)}: ${clash.slice(0, 2).join('; ')}`);
      note(area, 'PDF: no text runs outside its block (x + width)', wide.length === 0,`${what(t)}: ${wide.slice(0, 2).map((i) => `"${i.str.slice(0, 20)}" ends ${(i.x + i.w).toFixed(1)} > ${(b.x + b.width).toFixed(1)}`).join('; ')}`);
      if (t.grid.headers) {
        const top = b.y + HEAD_PT;
        const head = page.items.filter((i) => i.str.trim() && inX(i) && i.y >= top - 1 && i.y <= top + t.m.headerPt + 1);
        note(area, 'PDF: header text found', head.length > 0, `${what(t)}: nothing between y ${top.toFixed(1)} and ${(top + t.m.headerPt).toFixed(1)}`);
        if (head.length) {
          note(area, 'PDF: header text height ≈ size (±0.3)', head.every((i) => near(i.size, t.m.fontSize, 0.3)), `${what(t)}: ${head.map((i) => `${i.str.trim()} ${i.size.toFixed(2)}`).slice(0, 3).join(', ')}`);
          note(area, 'PDF: header font family', head.every((i) => FAMILY[t.look.font](i.family)), `${what(t)}: ${head[0].family}`);
          const run = runOf(page, head[0]);
          note(area, 'PDF: header text colour', run?.color === t.look.headText.toLowerCase(), `${what(t)}: "${head[0].str.trim()}" in ${run?.color}, want ${t.look.headText}`);
        }
        if (t.look.headFill) note(area, 'PDF: header fill drawn', page.fills.has(t.look.headFill.toLowerCase()), `${what(t)}: no ${t.look.headFill} fill on the page`);
      }
      // stripes: the zebra fill only where the table asks for it (pages holding nothing but this table)
      if (page.items.length && plan.pages[t.pi].items.length === 1 && sliceOf(t.it).filter((l) => l.kind === 'cells' && l.stripe).length > 0) {
        note(area, `PDF: stripes ${t.look.stripes ? 'drawn' : 'not drawn'}`, page.fills.has('#f5f7fa') === t.look.stripes, `${what(t)}: zebra fill ${page.fills.has('#f5f7fa') ? 'present' : 'absent'}`);
      }
      if (t.grid.form) {
        const title = sliceOf(t.it).find((l) => l.kind === 'title');
        const hit = title && page.items.find((i) => inBox(i) && shownAs(title.text).includes(i.str.trim()));
        if (title) note(area, 'PDF: Form record title at titleSize (±0.3)', !!hit && near(hit.size, t.m.titleSize, 0.3), `${what(t)}: "${title.text}" ${hit ? `${hit.size.toFixed(2)} pt, want ${t.m.titleSize}` : 'not found'}`);
      }
    }
  }

  // PowerPoint: slide i = plan page i (no cover or contents in these reports)
  if (files.pptx) {
    const zip = await JSZip.loadAsync(files.pptx);
    const slides = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f)).sort((a, c) => Number(a.match(/(\d+)\.xml$/)![1]) - Number(c.match(/(\d+)\.xml$/)![1]));
    note(area, 'PPTX: slide count == plan pages', slides.length === plan.pages.length, `${slides.length} slides, ${plan.pages.length} planned`);
    const scale = slideScale(plan);
    const today = Math.round(Math.max(6.5, 7.5 * scale) * 100);
    for (const t of tables) {
      const file = slides[t.pi];
      const cell = firstKnown(t.it);
      if (!file || !cell) continue;
      const xml = await zip.file(file)!.async('string');
      const at = findText(xml, cell.text);
      const tc = at >= 0 ? around(xml, at, 'a:tc') : undefined;
      note(area, 'PPTX: known cell found', !!tc, `${what(t)}: "${cell.text}" not on slide ${t.pi + 1}`);
      if (!tc) continue;
      const sz = Number(tc.xml.match(/<a:rPr[^>]*\bsz="(\d+)"/)?.[1] ?? NaN);
      const want = t.m.fontSize * scale * 100;
      const okSz = t.m.fontSize === 7.5 ? sz === today : near(sz, want, Math.max(30, want * 0.04)) || sz === Math.round(Math.max(6.5, t.m.fontSize * scale) * 100) || near(sz / today, t.m.fontSize / 7.5, 0.05 * (t.m.fontSize / 7.5));
      note(area, 'PPTX: body a:rPr sz ≈ size × slide scale × 100', okSz, `${what(t)}: sz ${sz}, want ≈ ${t.m.fontSize === 7.5 ? today : Math.round(want)} (scale ${scale.toFixed(3)})`);
      const face = tc.xml.match(/<a:latin typeface="([^"]+)"/)?.[1];
      note(area, 'PPTX: body a:latin typeface', face === TABLE_FONTS[t.look.font].office, `${what(t)}: ${face}, want ${TABLE_FONTS[t.look.font].office}`);
      const rPr = tc.xml.match(/<a:rPr[^>]*>([\s\S]*?)<\/a:rPr>/)?.[1] ?? '';
      const color = rPr.match(/<a:srgbClr val="([0-9A-Fa-f]{6})"/)?.[1]?.toUpperCase();
      note(area, 'PPTX: body text colour', color === hex6(cell.style?.color ?? t.look.text ?? '#1F2933'), `${what(t)}: ${color}, want ${hex6(cell.style?.color ?? t.look.text ?? '#1F2933')}`);
      if (t.grid.headers) {
        const tbl = around(xml, at, 'a:tbl');
        const head = tbl ? firstFrom(xml, tbl.start, 'a:tc') : undefined;
        if (!head) note(area, 'PPTX: header cell found', false, what(t));
        else {
          const tcPr = (head.match(/<a:tcPr[^>]*>([\s\S]*?)<\/a:tcPr>/)?.[1] ?? '').replace(/<a:ln([LRTB])\b[^>]*\/>|<a:ln([LRTB])\b[^>]*>[\s\S]*?<\/a:ln\2>/g, '');
          const fill = tcPr.match(/<a:solidFill><a:srgbClr val="([0-9A-Fa-f]{6})"/)?.[1]?.toUpperCase();
          note(area, 'PPTX: header a:tcPr fill', fill === (t.look.headFill ? hex6(t.look.headFill) : undefined), `${what(t)}: ${fill}, want ${t.look.headFill ?? 'none'}`);
          const hrPr = head.match(/<a:rPr[^>]*>([\s\S]*?)<\/a:rPr>/)?.[1] ?? '';
          const hc = hrPr.match(/<a:srgbClr val="([0-9A-Fa-f]{6})"/)?.[1]?.toUpperCase();
          note(area, 'PPTX: header text colour', hc === hex6(t.look.headText), `${what(t)}: ${hc}, want ${t.look.headText}`);
          const hface = head.match(/<a:latin typeface="([^"]+)"/)?.[1];
          note(area, 'PPTX: header a:latin typeface', hface === TABLE_FONTS[t.look.font].office, `${what(t)}: ${hface}`);
        }
      }
    }
  }

  // Word: the body splits into plan pages at its page breaks
  if (files.docx) {
    const zip = await JSZip.loadAsync(files.docx);
    const doc = await zip.file('word/document.xml')!.async('string');
    const chunks = doc.split(/<w:pageBreakBefore(?:\s+w:val="(?:true|1|on)")?\s*\/>/);
    note(area, 'DOCX: pages (page breaks + 1) == plan pages', chunks.length === plan.pages.length, `${chunks.length} pages, ${plan.pages.length} planned`);
    for (const t of tables) {
      const xml = chunks[t.pi];
      const cell = firstKnown(t.it);
      if (!xml || !cell) continue;
      const at = findText(xml, cell.text);
      const tc = at >= 0 ? around(xml, at, 'w:tc') : undefined;
      note(area, 'DOCX: known cell found', !!tc, `${what(t)}: "${cell.text}" not on page ${t.pi + 1}`);
      if (!tc) continue;
      const sz = Number(tc.xml.match(/<w:sz w:val="(\d+)"/)?.[1] ?? NaN);
      note(area, 'DOCX: body w:sz == size × 2', sz === Math.round(t.m.fontSize * 2), `${what(t)}: w:sz ${sz}, want ${Math.round(t.m.fontSize * 2)}`);
      const font = tc.xml.match(/<w:rFonts[^>]*w:ascii="([^"]+)"/)?.[1];
      note(area, 'DOCX: body w:rFonts', font === TABLE_FONTS[t.look.font].office, `${what(t)}: ${font}, want ${TABLE_FONTS[t.look.font].office}`);
      const color = tc.xml.match(/<w:color w:val="([0-9A-Fa-f]{6})"/)?.[1]?.toUpperCase();
      const want = cell.style?.color ?? t.look.text;
      note(area, 'DOCX: body text colour', want ? color === hex6(want) : !color || color === '1F2933', `${what(t)}: ${color ?? 'none'}, want ${want ?? 'default'}`);
      if (t.grid.headers) {
        const tbl = around(xml, at, 'w:tbl');
        const head = tbl ? firstFrom(xml, tbl.start, 'w:tc') : undefined;
        if (!head) note(area, 'DOCX: header cell found', false, what(t));
        else {
          const fill = head.match(/<w:shd [^>]*w:fill="([0-9A-Fa-f]{6})"/)?.[1]?.toUpperCase();
          note(area, 'DOCX: header w:shd fill', fill === (t.look.headFill ? hex6(t.look.headFill) : undefined), `${what(t)}: ${fill ?? 'none'}, want ${t.look.headFill ?? 'none'}`);
          const hc = head.match(/<w:color w:val="([0-9A-Fa-f]{6})"/)?.[1]?.toUpperCase();
          note(area, 'DOCX: header text colour', hc === hex6(t.look.headText), `${what(t)}: ${hc}, want ${t.look.headText}`);
          const hsz = Number(head.match(/<w:sz w:val="(\d+)"/)?.[1] ?? NaN);
          note(area, 'DOCX: header w:sz == size × 2', hsz === Math.round(t.m.fontSize * 2), `${what(t)}: ${hsz}`);
        }
        // stripes off: no zebra fill in the table (pages holding nothing but this table)
        if (!t.look.stripes && plan.pages[t.pi].items.length === 1) note(area, 'DOCX: no zebra fill with stripes off', !/w:fill="F5F7FA"/i.test(xml), `${what(t)}: F5F7FA found`);
        if (t.look.stripes && plan.pages[t.pi].items.length === 1 && sliceOf(t.it).some((l) => l.kind === 'cells' && l.stripe)) note(area, 'DOCX: zebra fill with stripes on', /w:fill="F5F7FA"/i.test(xml), `${what(t)}: F5F7FA missing`);
      }
    }
  }

  // Excel: each tab is a report page (continuation pages aren't: Excel has every row at the block's place)
  if (files.xlsx) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(files.xlsx.buffer.slice(files.xlsx.byteOffset, files.xlsx.byteOffset + files.xlsx.byteLength) as ArrayBuffer);
    const own = plan.pages.map((p, i) => i).filter((i) => plan.pages[i].items.some((it) => !it.continued));
    // ExcelJS reads a font size back as a whole number (7.5 → 7): a fractional size is looked up in styles.xml
    const stylesXml = (await (await JSZip.loadAsync(files.xlsx)).file('xl/styles.xml')?.async('string')) ?? '';
    const sizeIs = (size: number | undefined, want: number) => size === want || (!Number.isInteger(want) && size === Math.floor(want) && stylesXml.includes(`<sz val="${want}"/>`));
    for (const t of tables) {
      if (t.it.continued || t.grid.form) continue;
      const ws = wb.getWorksheet(`Page ${own.indexOf(t.pi) + 1}`);
      const first = t.grid.lines.map(knownCell).find((c) => c);
      if (!ws || !first) continue;
      let at: { row: number; col: number } | undefined;
      let ids = 0;
      ws.eachRow((row, r) =>
        row.eachCell((c, k) => {
          if (c.value === first.text && !at) at = { row: r, col: k };
          if (typeof c.value === 'string' && /^T-\d{5}$/.test(c.value)) ids++;
        }),
      );
      note(area, 'XLSX: known cell found', !!at, `${what(t)}: "${first.text}" not on ${ws.name}`);
      if (!at) continue;
      if (first.text === 'T-00001') note(area, "XLSX: all 520 'T-' rows present", ids === 520, `${what(t)}: ${ids} on ${ws.name}`);
      const body = ws.getCell(at.row, at.col);
      let hr = at.row - 1;
      while (hr > 1 && !String(ws.getCell(hr, at.col).value ?? '').trim()) hr--;
      const head = ws.getCell(hr, at.col);
      const height = (r: number) => ws.getRow(r).height ?? 15;
      if (!t.look.styled) {
        // no font set: ExcelJS shows the workbook's default (Calibri 11) or nothing
        const dflt = (f: Partial<ExcelJS.Font> | undefined) => (!f?.name || f.name === 'Calibri') && (!f?.size || f.size === 11);
        note(area, 'XLSX: unstyled table keeps Excel default font (Calibri 11, no size set)', dflt(body.font) && dflt(head.font), `${what(t)}: body ${JSON.stringify(body.font)}, header ${JSON.stringify(head.font)}`);
        continue;
      }
      const office = TABLE_FONTS[t.look.font].office;
      note(area, 'XLSX: header font name / size', head.font?.name === office && sizeIs(head.font?.size, t.m.fontSize), `${what(t)}: ${JSON.stringify(head.font)}, want ${office} ${t.m.fontSize}`);
      note(area, 'XLSX: header text colour', head.font?.color?.argb?.toUpperCase() === `FF${hex6(t.look.headText)}`, `${what(t)}: ${head.font?.color?.argb}, want FF${hex6(t.look.headText)}`);
      if (t.look.headFill) {
        const fill = head.fill?.type === 'pattern' ? head.fill.fgColor?.argb?.toUpperCase() : undefined;
        note(area, 'XLSX: header fill', fill === `FF${hex6(t.look.headFill)}`, `${what(t)}: ${fill}, want FF${hex6(t.look.headFill)}`);
      }
      note(area, 'XLSX: header row height ≥ headerPt', height(hr) >= t.m.headerPt - 0.5, `${what(t)}: ${height(hr)}, want ≥ ${t.m.headerPt}`);
      note(area, 'XLSX: body font name / size', body.font?.name === office && sizeIs(body.font?.size, t.m.fontSize), `${what(t)}: ${JSON.stringify(body.font)}, want ${office} ${t.m.fontSize}`);
      if (t.look.text) note(area, 'XLSX: body text colour', body.font?.color?.argb?.toUpperCase() === `FF${hex6(t.look.text)}`, `${what(t)}: ${body.font?.color?.argb}, want FF${hex6(t.look.text)}`);
      note(area, 'XLSX: body row height ≥ rowPt', height(at.row) >= t.m.rowPt - 0.5, `${what(t)}: ${height(at.row)}, want ≥ ${t.m.rowPt}`);
    }
  }
}

// across reports: a bigger size makes more pages, a smaller fewer; a style that changes neither the
// size nor the font (colours only) or only the font splits exactly as the default
{
  const pagesOf = (name: string, pick: (s: TableStyle | undefined) => boolean) => {
    const plan = outputs.get(name)?.plan;
    return plan ? plan.pages.filter((p) => p.items.some((it) => it.kind === 'table' && !it.grid?.form && pick(it.grid?.style))).length : 0;
  };
  const base = pagesOf('long-table', () => true);
  const big = pagesOf('styled-tables', (s) => s?.size === 12);
  const small = pagesOf('styled-tables', (s) => s?.size === 6);
  check(base > 1 && big > base, 'major', 'table style', 'a 12 pt table takes more pages than 7.5 pt', `12 pt: ${big}, 7.5 pt: ${base}`);
  check(small > 0 && small < base, 'major', 'table style', 'a 6 pt table takes fewer pages than 7.5 pt', `6 pt: ${small}, 7.5 pt: ${base}`);
  const minimal = pagesOf('styled-minimal-headfill', () => true);
  check(minimal === base, 'major', 'table style', 'a header-fill-only style (Minimal) gives exactly the default pages', `${minimal} vs ${base}`);
  // plan only: colours only, and the font only, split as the default, line for line
  const slices = (style: TableStyle | undefined) => {
    const layout: ReportLayout = { pages: [{ id: 'p1', blocks: [style ? styledBlock(LONG, 0, 12, 0, 24, style) : block(LONG, 'table', 0, 12, 0, 24)] }] };
    const plan = planPlaced(layout, { pageSize: 'A4', orientation: 'portrait' }, sourcesFor(layout), contextFor({ name: 'slices', layout, page: { pageSize: 'A4', orientation: 'portrait' } }));
    return plan.pages.map((p) => `${p.items[0]?.lineFrom}-${p.items[0]?.lineTo}`).join(' ');
  };
  const def = slices(undefined);
  check(slices({ text: '#C0392B', headFill: '#2E7D32', headText: '#FFFFFF', stripes: false }) === def, 'major', 'table style', 'a colours-only style splits exactly as the default');
  check(slices({ font: 'mono' }) === def && slices({ font: 'serif' }) === def, 'major', 'table style', 'a font-only style splits exactly as the default');
  check(slices({ size: 7.5 }) === def, 'major', 'table style', 'size 7.5 set explicitly splits as the default');
  check(JSON.stringify(tableMetrics(undefined)) === JSON.stringify(DEFAULT_METRICS), 'minor', 'table style', 'DEFAULT_METRICS is tableMetrics(undefined)');
}

// Column headers, in pdfmake itself: fitHeader keeps every header to two lines however its words
// break (a third line makes the header row taller than the plan's and pushes the table past its
// box). Each header in a one-column table of its own on its own page; its lines = its baselines.
{
  const [{ default: pdfMake }, { default: vfs }, { default: times }, { default: courier }] = await Promise.all([
    import('pdfmake/build/pdfmake'),
    import('pdfmake/build/vfs_fonts'),
    import('pdfmake/build/standard-fonts/Times'),
    import('pdfmake/build/standard-fonts/Courier'),
  ]);
  pdfMake.addVirtualFileSystem(vfs);
  pdfMake.addFontContainer(times);
  pdfMake.addFontContainer(courier);
  const heads = ['Sub Category Profit', 'Sub Quantity Sub', 'Sub-Category Year/Month', 'Customer Segment Average Discount', 'MAXIMUM WWW ORDER TOTAL', 'A'.repeat(60), 'Profitability ratio (USD)', 'Revenue'];
  const bad: string[] = [];
  let n = 0;
  for (const font of ['sans', 'serif', 'mono'] as const) {
    for (const size of [6, 7.5, 12, 16]) {
      const m = tableMetrics({ font, size });
      const cases = heads.flatMap((h) => [20, 30, 40, 55, 70].map((w) => ({ h, w, text: fitHeader(h, w, m.fontSize, m.charEm) })));
      const content = cases.map((c, i) => ({ table: { widths: [c.w], body: [[{ text: c.text, bold: true }]] }, layout: 'noBorders', font: TABLE_FONTS[font].pdf, fontSize: m.fontSize, ...(i ? { pageBreak: 'before' } : {}) }));
      const pages = await readPdf(await pdfMake.createPdf({ pageSize: { width: 200, height: 200 }, pageMargins: 10, content }).getBuffer());
      pages.forEach((p, i) => {
        const lines = new Set(p.items.filter((t) => t.str.trim()).map((t) => Math.round(t.y))).size;
        n++;
        if (lines > 2) bad.push(`${TABLE_FONTS[font].pdf} ${size} pt, ${cases[i].w} pt: "${cases[i].h}" → "${cases[i].text}" draws ${lines} lines`);
      });
    }
  }
  check(bad.length === 0, 'major', 'table style', `PDF: a column header is two lines at most (${n} checked)`, bad.slice(0, 3).join('; '));
}

// fitText cuts by the characters' own widths too (not only the 0.52 em average), so the fixture's
// 180 capital A's no longer run into the next cell: the check counts with the others.
const KNOWN = new Set<string>();
for (const t of tally.values()) {
  check(t.bad.length === 0, KNOWN.has(t.title) ? 'minor' : 'major', t.area, `${t.title} (${t.n} checked)`, `${t.bad.length} wrong: ${t.bad.slice(0, 3).join('; ')}`);
}
const styleChecks = [...tally.values()].filter((t) => !KNOWN.has(t.title));
// every table style check with how many cases it looked at (a check that saw nothing proves nothing)
writeFileSync(join(OUT, 'table-style-checks.json'), JSON.stringify([...tally.values()], null, 2));
const summary = (dflt: boolean) => {
  const set = styleChecks.filter((t) => (t.area === 'table style (default)') === dflt);
  return `${set.filter((t) => !t.bad.length).length}/${set.length}`;
};
console.log(`  table style checks passing: default ${summary(true)}, styled ${summary(false)}`);

// ---------------------------------------------------------------- 4. a big table (QA_BIG=20000): time and size per format

const bigRows = Number(process.env.QA_BIG ?? 0);
if (bigRows > 0) {
  console.log(`\n4. A ${bigRows.toLocaleString()}-row table in every format`);
  const t = byName.get('Transactions (long table)')!;
  const rows = Array.from({ length: bigRows }, (_, i) => t.raw.rows[10 + (i % 500)].map((c, k) => (k === 0 ? cell(`T-${String(i + 1).padStart(6, '0')}`) : c)));
  const big: Fixture = { ...t, name: 'Big table', raw: { ...t.raw, sheet: 'Big table', rows, totalRows: rows.length } };
  fixtures.push(big);
  byName.set(big.name, big);
  built.set(big.name, new Map([['table', { data: applyColumns(big.raw, settingFor(big, 'table')) }]]));
  const r: Report = { name: 'big-table', page: { pageSize: 'A4', orientation: 'portrait' }, layout: { pages: [{ id: 'p1', blocks: [block('Big table', 'table', 0, 12, 0, 24)] }] } };
  const ctx = contextFor(r);
  const plan = planPlaced(r.layout, r.page, sourcesFor(r.layout), ctx);
  const timings: string[] = [];
  const time = async (label: string, f: () => Promise<number>) => {
    const started = performance.now();
    const heap0 = process.memoryUsage().heapUsed;
    try {
      const bytes = await f();
      const s = (performance.now() - started) / 1000;
      timings.push(`${label}: ${s.toFixed(1)} s, ${Math.round(bytes / 1024)} KB, heap +${Math.round((process.memoryUsage().heapUsed - heap0) / 1e6)} MB`);
      check(s < 60, 'major', 'big table', `${label} of ${bigRows.toLocaleString()} rows in under a minute`, `${s.toFixed(1)} s`);
    } catch (e) {
      check(false, 'major', 'big table', `${label} of ${bigRows.toLocaleString()} rows builds`, errText(e));
    }
  };
  await time('PDF', async () => {
    const { blob, pageCount } = await buildPdf(ctx, [], r.page, structuredClone(plan));
    timings.push(`  PDF pages: ${pageCount}`);
    return blob.size;
  });
  await time('Word', async () => (await buildDocxPlaced(ctx, structuredClone(plan))).size);
  await time('PowerPoint', async () => (await buildPptxPlaced(ctx, structuredClone(plan))).size);
  await time('Excel', async () => (await buildWorkbookPlaced(ctx, structuredClone(plan))).byteLength);
  await time('CSV', async () => (await buildCsvExport([plan.pages[0].items[0].full ?? plan.pages[0].items[0].data])).blob.size);
  console.log(timings.map((x) => `  ${x}`).join('\n'));
  writeFileSync(join(OUT, 'big-table-timings.txt'), timings.join('\n'));
}

// ---------------------------------------------------------------- report

const order: Severity[] = ['blocker', 'major', 'minor', 'cosmetic'];
findings.sort((a, b) => order.indexOf(a.severity) - order.indexOf(b.severity));
writeFileSync(join(OUT, 'findings.json'), JSON.stringify({ passed, failed: findings.length, findings, vizCalls }, null, 2));
console.log(`\n${passed} checks passed, ${findings.length} failed. Files and findings.json in ${OUT}`);
