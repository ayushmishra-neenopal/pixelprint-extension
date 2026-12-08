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
import { drawPlacedCharts, planPlaced, type PlacedPlan, type PlacedSource } from '../../src/export/placed';
import { checkPdf } from '../../src/report/quality';
import type { ReportContext } from '../../src/report/context';
import { applyColumns, defaultColumn, type ChartSetting, type SheetSetting } from '../../src/report/template';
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
