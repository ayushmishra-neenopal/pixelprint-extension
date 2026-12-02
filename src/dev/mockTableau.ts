// Development only (Phase 6): a stand-in for Tableau, so the panel can be checked in a normal
// browser at any size and in both modes. Loaded only when the URL has ?mock
// (e.g. http://localhost:5173/index.html?mock&mode=viewing). Never used inside Tableau.
//
// It replaces tableau.extensions with a fake dashboard (three sheets, two filters, one
// parameter) shaped exactly like what the real API returns to our readers. Configure…
// opens the real dialog page in an overlay; the dialog talks back through
// window.__pixelprintMockDialog. Settings are kept in localStorage.

type Value = { value: unknown; nativeValue: unknown; formattedValue: string };
type Col = { fieldName: string; fieldId: string; dataType: string; index: number };
type Sheet = { name: string; columns: Col[]; rows: Value[][]; filters: unknown[]; spec?: unknown };
// 5c-5: a field on Rows/Columns or an encoding, shaped like the API's FieldInstance
const field = (c: Col, role: 'dimension' | 'measure', continuous: boolean) => ({ name: c.fieldName, fieldId: c.fieldId, role, columnType: continuous ? 'continuous' : 'discrete', dataType: c.dataType });

const DS = '[federated.mock]';
const CURRENCIES = ['USD', 'EUR', 'GBP', 'INR'];
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const num = (v: number, prefix = '') => `${v < 0 ? (prefix ? `${prefix}-` : '-') : prefix}${Math.abs(v).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
const v = (value: unknown, formatted: string): Value => ({ value, nativeValue: value, formattedValue: formatted });
const nul = (): Value => ({ value: '%null%', nativeValue: null, formattedValue: 'Null' });
const col = (fieldName: string, id: string, dataType: string, index: number): Col => ({ fieldName, fieldId: `${DS}.[${id}]`, dataType, index });

function cashSheet(): Sheet {
  const columns = [
    col('Currency Code', 'none:Currency Code:nk', 'string', 0),
    col('.Grp As Of Date', 'none:.Grp As Of Date:ok', 'date', 1),
    col('Type Code Description', 'none:Type Code Description:nk', 'string', 2),
    col('AGG(Amount (chg from prior day))', 'usr:Calculation_1:qk', 'float', 3),
    col('AGG(Amount USD (densified))', 'usr:Calculation_2:qk', 'float', 4),
    col('AGG(Positive/Negative CF Chg From Prior Day)', 'usr:Calculation_3:nk', 'string', 5),
  ];
  const rows: Value[][] = [];
  CURRENCIES.forEach((cur, ci) => {
    let balance = 40000 + ci * 15000;
    for (let d = 1; d <= 30; d++) {
      const date = new Date(Date.UTC(2024, 11, d));
      const change = Math.round((Math.sin(d / 2.5 + ci) * 6000 + ((d * 37) % 11) * 180 - 900) * 100) / 100;
      balance += change;
      rows.push([
        v(cur, cur),
        v(date, `${String(d).padStart(2, '0')}-Dec-24`),
        v('Closing Available', 'Closing Available'),
        d === 1 ? nul() : v(change, num(change)),
        v(Math.round(balance * 100) / 100, num(Math.round(balance * 100) / 100, '$')),
        v(change < 0 ? 'Negative Cashflow' : 'Positive Cashflow', change < 0 ? 'Negative Cashflow' : 'Positive Cashflow'),
      ]);
    }
  });
  return {
    name: 'Balance and Cashflow Over Time',
    columns,
    rows,
    filters: [categorical('Currency Code', CURRENCIES, false), categorical('File Bank', ['QQQQ', 'XXXX'], true)],
    // as the real sheet: Currency Code on Rows (one panel per currency), balance + change on a dual
    // axis, date continuous on Columns; an "All" card, then the cards NOT in Rows order
    spec: {
      rowFields: [field(columns[0], 'dimension', false), field(columns[4], 'measure', true), field(columns[3], 'measure', true)],
      columnFields: [field(columns[1], 'dimension', true)],
      marksSpecifications: [
        { primitiveType: 'line', encodings: [] },
        { primitiveType: 'bar', encodings: [{ type: 'color', field: field(columns[5], 'measure', false) }, { type: 'tooltip', field: field(columns[3], 'measure', true) }] },
        { primitiveType: 'area', encodings: [{ type: 'color', field: field(columns[2], 'dimension', false) }, { type: 'label', field: field(columns[4], 'measure', true) }] },
      ],
      activeMarksSpecificationIndex: 0,
    },
  };
}

function summarySheet(): Sheet {
  const columns = [col('Currency Code', 'none:Currency Code:nk', 'string', 0), col('SUM(Amount USD)', 'sum:Amount USD:qk', 'float', 1), col('SUM(Number of Records)', 'sum:Number of Records:qk', 'int', 2)];
  const rows = CURRENCIES.map((cur, i) => {
    const usd = [4014503687.46, 522679943.88, 4775708265.94, 108285244.98][i];
    const n = [46040, 14720, 20200, 10080][i];
    return [v(cur, cur), v(usd, num(usd, '$')), v(n, n.toLocaleString('en-US'))];
  });
  // horizontal bars: Currency Code on Rows, the amount on Columns
  const spec = {
    rowFields: [field(columns[0], 'dimension', false)],
    columnFields: [field(columns[1], 'measure', true)],
    marksSpecifications: [{ primitiveType: 'bar', encodings: [{ type: 'label', field: field(columns[1], 'measure', true) }] }],
    activeMarksSpecificationIndex: 0,
  };
  return { name: 'Summary by Currency', columns, rows, filters: [categorical('Currency Code', CURRENCIES, false)], spec };
}

/** A pie: a visual Office can't edit, so "Tableau visual from the sheet" gets Tableau's picture of it. */
function pieSheet(): Sheet {
  const columns = [col('Currency Code', 'none:Currency Code:nk', 'string', 0), col('SUM(Amount USD)', 'sum:Amount USD:qk', 'float', 1)];
  const rows = CURRENCIES.map((cur, i) => {
    const usd = [4014503687.46, 522679943.88, 4775708265.94, 108285244.98][i];
    return [v(cur, cur), v(usd, num(usd, '$'))];
  });
  const spec = {
    rowFields: [],
    columnFields: [],
    marksSpecifications: [{ primitiveType: 'pie', encodings: [{ type: 'color', field: field(columns[0], 'dimension', false) }, { type: 'angle', field: field(columns[1], 'measure', true) }] }],
    activeMarksSpecificationIndex: 0,
  };
  return { name: 'Share by Currency', columns, rows, filters: [categorical('Currency Code', CURRENCIES, false)], spec };
}

/**
 * Stand-in for Tableau's createVizImageAsync (spec version 2): a plain SVG in Tableau's shape
 * (size in mm, no viewBox), a pie when the mark is a pie, else bars. Only so the mock can test
 * "Tableau visual from the sheet"; inside Tableau, Tableau draws it.
 */
async function mockVizImage(spec: { data: { values: Array<Record<string, unknown>> }; vizlayout?: { size?: { width: number; height: number } }; defaultencoding?: Record<string, { field?: string } | string> }): Promise<string> {
  await delay(120);
  const w = spec.vizlayout?.size?.width ?? 640;
  const h = spec.vizlayout?.size?.height ?? 300;
  const enc = spec.defaultencoding ?? {};
  const mark = String(enc.mark ?? 'bar').toLowerCase();
  // as real Tableau (2025): createVizImageAsync refuses pie marks
  if (mark === 'pie' || mark === 'density' || mark === 'map') throw new Error('internal-error: {"vizapiErrorMsg":"Invalid mark type"}');
  const values = spec.data.values;
  const keys = Object.keys(values[0] ?? {});
  const measure = keys.find((k) => typeof values[0][k] === 'number') ?? keys[1];
  const label = keys.find((k) => k !== measure) ?? keys[0];
  const colors = ['#4E79A7', '#F28E2B', '#E15759', '#76B7B2', '#59A14F', '#EDC948'];
  const total = values.reduce((n, r) => n + Math.abs(Number(r[measure]) || 0), 0) || 1;
  let body = '';
  if (mark === 'pie') {
    const cx = w * 0.35, cy = h / 2, r = Math.min(w, h) * 0.38;
    let a = -Math.PI / 2;
    values.forEach((row, i) => {
      const da = (Math.abs(Number(row[measure]) || 0) / total) * Math.PI * 2;
      const [x1, y1, x2, y2] = [cx + r * Math.cos(a), cy + r * Math.sin(a), cx + r * Math.cos(a + da), cy + r * Math.sin(a + da)];
      body += `<path d="M${cx},${cy} L${x1},${y1} A${r},${r} 0 ${da > Math.PI ? 1 : 0} 1 ${x2},${y2} Z" fill="${colors[i % colors.length]}" stroke="#fff"/>`;
      body += `<rect x="${w * 0.72}" y="${30 + i * 24}" width="12" height="12" fill="${colors[i % colors.length]}"/><text x="${w * 0.72 + 18}" y="${41 + i * 24}" font-family="Tableau Book" font-size="13" fill="#333">${String(row[label])}</text>`;
      a += da;
    });
  } else {
    const max = Math.max(...values.map((r) => Math.abs(Number(r[measure]) || 0)), 1);
    const bw = (w - 80) / Math.max(1, values.length);
    values.forEach((row, i) => {
      const bh = ((Math.abs(Number(row[measure]) || 0) / max) * (h - 60)) | 0;
      body += `<rect x="${60 + i * bw + 4}" y="${h - 30 - bh}" width="${bw - 8}" height="${bh}" fill="${colors[0]}"/><text x="${60 + i * bw + bw / 2}" y="${h - 12}" font-family="Tableau Book" font-size="12" text-anchor="middle" fill="#333">${String(row[label])}</text>`;
    });
  }
  const mm = (px: number) => ((px * 25.4) / 96).toFixed(4);
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${mm(w)}mm" height="${mm(h)}mm"><rect width="${w}" height="${h}" fill="#fff"/>${body}</svg>`;
}

/** Stacked bars (Superstore-like): Category on Columns, SUM(Sales) on Rows, Segment on Colour. */
function stackSheet(): Sheet {
  const columns = [col('Category', 'none:Category:nk', 'string', 0), col('Segment', 'none:Segment:nk', 'string', 1), col('SUM(Sales)', 'sum:Sales:qk', 'float', 2)];
  const cats = ['Accessories', 'Furniture', 'Office Supplies', 'Services', 'Technology'];
  const segs = ['Consumer', 'Corporate', 'Home Office'];
  const vals = [[43860, 44010, 34590], [42640, 41980, 38020], [41205, 43100, 40820], [38215, 42443, 40790], [36826, 44788, 40762]];
  const rows: Value[][] = [];
  cats.forEach((c, i) => segs.forEach((g, j) => rows.push([v(c, c), v(g, g), v(vals[i][j], vals[i][j].toLocaleString('en-US', { minimumFractionDigits: 2 }))])));
  const spec = {
    rowFields: [field(columns[2], 'measure', true)],
    columnFields: [field(columns[0], 'dimension', false)],
    marksSpecifications: [{ primitiveType: 'bar', encodings: [{ type: 'color', field: field(columns[1], 'dimension', false) }] }],
    activeMarksSpecificationIndex: 0,
  };
  return { name: '04 Stacked Bars', columns, rows, filters: [], spec };
}

/** Treemap (Superstore-like): Category › Segment on Label/Detail, SUM(Sales) on Size, SUM(Profit) on Colour, Square marks. */
function treemapSheet(): Sheet {
  const columns = [col('Category', 'none:Category:nk', 'string', 0), col('Segment', 'none:Segment:nk', 'string', 1), col('SUM(Sales)', 'sum:Sales:qk', 'float', 2), col('SUM(Profit)', 'sum:Profit:qk', 'float', 3)];
  const cats = ['Technology', 'Furniture', 'Office Supplies'];
  const segs = ['Consumer', 'Corporate', 'Home Office'];
  const sales = [[36826, 44788, 40762], [42640, 41980, 38020], [41205, 43100, 20820]];
  const profit = [[6120, 7450, 5980], [-1240, 860, 2140], [4310, 5020, -380]];
  const rows: Value[][] = [];
  const money = (n: number) => n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  cats.forEach((c, i) => segs.forEach((g, j) => rows.push([v(c, c), v(g, g), v(sales[i][j], money(sales[i][j])), v(profit[i][j], money(profit[i][j]))])));
  const spec = {
    rowFields: [],
    columnFields: [],
    marksSpecifications: [
      {
        primitiveType: 'square',
        encodings: [
          { type: 'label', field: field(columns[0], 'dimension', false) },
          { type: 'detail', field: field(columns[1], 'dimension', false) },
          { type: 'size', field: field(columns[2], 'measure', true) },
          { type: 'color', field: field(columns[3], 'measure', true) },
        ],
      },
    ],
    activeMarksSpecificationIndex: 0,
  };
  return { name: '21 Treemap', columns, rows, filters: [], spec };
}

/** Histogram on a bin field (as the sample workbook's "27 Continuous Histogram"): Tableau sends a BIN's
 *  index as its value (10, 9 … 0) and the bin's start as its text (27, 24 … 0). */
function binSheet(): Sheet {
  const columns = [col('Quantity (bin)', 'none:Quantity (bin):ok', 'int', 0), col('CNT(Quantity)', 'cnt:Quantity:qk', 'int', 1)];
  const starts = [27, 24, 22, 19, 16, 14, 11, 8, 5, 3, 0];
  const counts = [24, 72, 72, 72, 48, 72, 72, 48, 75, 75, 50];
  const rows: Value[][] = starts.map((start, i) => [v(10 - i, String(start)), v(counts[i], String(counts[i]))]);
  const spec = { rowFields: [field(columns[1], 'measure', true)], columnFields: [field(columns[0], 'dimension', false)], marksSpecifications: [{ primitiveType: 'bar', encodings: [] }], activeMarksSpecificationIndex: 0 };
  return { name: '27 Continuous Histogram', columns, rows, filters: [], spec };
}

/** Scatter plot (Superstore-like): SUM(Sales) on Columns, SUM(Profit) on Rows, Category on Colour, Sub-Category on Detail. */
function scatterSheet(): Sheet {
  const columns = [col('Category', 'none:Category:nk', 'string', 0), col('Sub-Category', 'none:Sub-Category:nk', 'string', 1), col('SUM(Sales)', 'sum:Sales:qk', 'float', 2), col('SUM(Profit)', 'sum:Profit:qk', 'float', 3)];
  const data: Array<[string, string, number, number]> = [
    ['Furniture', 'Bookcases', 114880, -3473], ['Furniture', 'Chairs', 328449, 26590], ['Furniture', 'Furnishings', 91705, 13059], ['Furniture', 'Tables', 206966, -17725],
    ['Office Supplies', 'Appliances', 107532, 18138], ['Office Supplies', 'Binders', 203413, 30222], ['Office Supplies', 'Paper', 78479, 34054], ['Office Supplies', 'Storage', 223844, 21279], ['Office Supplies', 'Supplies', 46674, -1189],
    ['Technology', 'Accessories', 167380, 41937], ['Technology', 'Copiers', 149528, 55618], ['Technology', 'Machines', 189239, 3385], ['Technology', 'Phones', 330007, 44516],
  ];
  const money = (n: number) => n.toLocaleString('en-US', { style: 'currency', currency: 'USD', maximumFractionDigits: 0 });
  const rows: Value[][] = data.map(([c, sc, sales, profit]) => [v(c, c), v(sc, sc), v(sales, money(sales)), v(profit, money(profit))]);
  const spec = {
    rowFields: [field(columns[3], 'measure', true)],
    columnFields: [field(columns[2], 'measure', true)],
    marksSpecifications: [{ primitiveType: 'circle', encodings: [{ type: 'color', field: field(columns[0], 'dimension', false) }, { type: 'detail', field: field(columns[1], 'dimension', false) }] }],
    activeMarksSpecificationIndex: 0,
  };
  return { name: '17 Scatter Plot', columns, rows, filters: [], spec };
}

/** Density map (as the sample workbook's "19 Density Map"): Longitude on Columns, Latitude on Rows, State on Detail, Density marks. */
function densitySheet(): Sheet {
  const columns = [col('State', 'none:State:nk', 'string', 0), col('Longitude (generated)', 'avg:Longitude (generated):qk', 'float', 1), col('Latitude (generated)', 'avg:Latitude (generated):qk', 'float', 2)];
  const states: Array<[string, number, number]> = [['California', -119.4, 36.8], ['Texas', -99.9, 31.0], ['New York', -74.9, 42.9], ['Florida', -81.5, 27.7], ['Illinois', -89.2, 40.0], ['Washington', -120.7, 47.4]];
  const rows: Value[][] = states.map(([st, lon, lat]) => [v(st, st), v(lon, String(lon)), v(lat, String(lat))]);
  const spec = {
    rowFields: [field(columns[2], 'measure', true)],
    columnFields: [field(columns[1], 'measure', true)],
    marksSpecifications: [{ primitiveType: 'density', encodings: [{ type: 'detail', field: field(columns[0], 'dimension', false) }] }],
    activeMarksSpecificationIndex: 0,
  };
  return { name: '19 Density Map', columns, rows, filters: [], spec };
}

/** Text table / highlight table (Superstore-like): Segment on Rows, Region on Columns, a measure on Text (and Colour). */
function crossSheet(name: string, measure: string, values: number[][], highlight: boolean): Sheet {
  const columns = [col('Segment', 'none:Segment:nk', 'string', 0), col('Region', 'none:Region:nk', 'string', 1), col(`SUM(${measure})`, `sum:${measure}:qk`, 'float', 2)];
  const segments = ['Consumer', 'Corporate', 'Home Office'];
  const regions = ['Central', 'East', 'South', 'West'];
  const rows: Value[][] = [];
  segments.forEach((sg, i) => regions.forEach((rg, j) => rows.push([v(sg, sg), v(rg, rg), v(values[i][j], values[i][j].toLocaleString('en-US'))])));
  const m = field(columns[2], 'measure', true);
  const spec = {
    rowFields: [field(columns[0], 'dimension', false)],
    columnFields: [field(columns[1], 'dimension', false)],
    marksSpecifications: [{ primitiveType: highlight ? 'square' : 'text', encodings: [{ type: 'text', field: m }, ...(highlight ? [{ type: 'color', field: m }] : [])] }],
    activeMarksSpecificationIndex: 0,
  };
  return { name, columns, rows, filters: [], spec };
}

function textSheet(): Sheet {
  return { name: 'Learn More', columns: [col('Learn More', 'none:Learn More:nk', 'string', 0)], rows: [[v('Learn more about this dashboard', 'Learn more about this dashboard')]], filters: [] };
}

function categorical(field: string, values: string[], all: boolean) {
  return {
    fieldName: field,
    fieldId: `${DS}.[${field}]`,
    filterType: 'categorical',
    isAllSelected: all,
    isExcludeMode: false,
    appliedValues: values.map((x) => ({ value: x, formattedValue: x, nativeValue: x })),
  };
}

function worksheet(s: Sheet) {
  const page = (rows: Value[][]) => ({ columns: s.columns, data: rows, totalRowCount: rows.length, isTotalRowCountLimited: false, marksInfo: [], isSummary: true, name: s.name });
  return {
    name: s.name,
    sheetType: 'worksheet',
    async getSummaryDataReaderAsync(pageRowCount?: number) {
      await delay(60);
      const size = pageRowCount ?? 10000;
      return {
        totalRowCount: s.rows.length,
        pageCount: Math.max(1, Math.ceil(s.rows.length / size)),
        getPageAsync: async (i: number) => page(s.rows.slice(i * size, (i + 1) * size)),
        getAllPagesAsync: async () => {
          await delay(250); // feel a real read
          return page(s.rows);
        },
        releaseAsync: async () => undefined,
      };
    },
    getSummaryColumnsInfoAsync: async () => s.columns,
    // 5c-1/5c-5: a spec in the shape of the API's VisualSpecification (the real one comes from Tableau);
    // a sheet without one is a text table
    getVisualSpecificationAsync: async () =>
      s.spec ?? { rowFields: [], columnFields: [], marksSpecifications: [{ primitiveType: 'text', encodings: [{ type: 'text', field: field(s.columns[0], 'dimension', false) }] }], activeMarksSpecificationIndex: 0 },
    getFiltersAsync: async () => s.filters,
    addEventListener: () => () => undefined,
  };
}

const delay = (ms: number) => new Promise((r) => setTimeout(r, ms));

export function installMock(): void {
  const params = new URLSearchParams(location.search);
  const mode = params.get('mode') === 'viewing' ? 'viewing' : 'authoring';
  const sheets = [
    cashSheet(),
    summarySheet(),
    pieSheet(),
    stackSheet(),
    treemapSheet(),
    scatterSheet(),
    binSheet(),
    densitySheet(),
    crossSheet('Sales by Segment and Region', 'Sales', [[47725, 47490, 48675, 47300], [54100, 54860, 54340, 55100], [49875, 50300, 48785, 50350]], false),
    crossSheet('Profit Highlight Table', 'Profit', [[5228, 4786, 4561, 4468], [5890, 5708, 5573, 5539], [5325, 5490, 4970, 4572]], true),
    textSheet(),
  ];
  const worksheets = sheets.map(worksheet);
  const parameter = {
    name: 'Select Dimension',
    id: '[Parameters].[Parameter 1]',
    dataType: 'string',
    currentValue: { value: 'Currency', nativeValue: 'Currency', formattedValue: 'Currency' },
    addEventListener: () => () => undefined,
  };
  const KEY = 'pixelprint.mock.settings';
  const load = (): Record<string, string> => {
    try {
      return JSON.parse(localStorage.getItem(KEY) ?? '{}');
    } catch {
      return {};
    }
  };
  let settings = load();
  let configure: (() => unknown) | undefined;

  // the page that opened this one as a popup window (the mock draws popups as an iframe overlay)
  type Bridge = { payload: string; close(result: string): void; cancel(): void };
  const opener = (): Bridge | undefined => {
    try {
      return window.parent !== window ? (window.parent as unknown as { __pixelprintMockDialog?: Bridge }).__pixelprintMockDialog : undefined;
    } catch {
      return undefined;
    }
  };
  // PixelPrint's own object on the dashboard: tiled, or floating with ?floating (then it can resize)
  const floating = params.has('floating');
  const self = {
    id: 99,
    type: 'extension',
    name: 'PixelPrint',
    isFloating: floating,
    isVisible: true,
    // tiled: a strip across the top of the 1200 × 800 dashboard (a common place for an extension)
    position: floating ? { x: 24, y: 24 } : { x: 0, y: 0 },
    size: floating ? { width: 640, height: 480 } : { width: 1200, height: 140 },
  };
  const showMockFrame = () => {
    const el = document.getElementById('pp-entry');
    if (!el || !self.isFloating) return;
    Object.assign(el.style, { left: `${self.position.x}px`, top: `${self.position.y}px`, right: 'auto', bottom: 'auto', width: `${self.size.width}px`, height: `${self.size.height}px`, outline: '2px dashed #2f80ed', outlineOffset: '0' });
  };
  if (floating) new MutationObserver(showMockFrame).observe(document.body, { childList: true });
  const extensions = {
    async initializeAsync(opts?: { configure?: () => unknown }) {
      configure = opts?.configure;
      await delay(150);
    },
    /** As Tableau: a popup window gets the dashboard too, plus what its opener sent it. */
    async initializeDialogAsync() {
      await delay(150);
      return opener()?.payload ?? '';
    },
    createVizImageAsync: mockVizImage,
    dashboardObjectId: self.id,
    environment: { mode, context: 'desktop', apiVersion: '1.17.0 (mock)', tableauVersion: 'mock', operatingSystem: 'windows', locale: 'en-us' },
    dashboardContent: {
      dashboard: {
        name: 'Closing Ledger Balances and Daily Cashflow',
        worksheets,
        objects: [...worksheets.map((w, i) => ({ id: 10 + i, type: 'worksheet', worksheet: w, name: w.name })), self],
        getParametersAsync: async () => [parameter],
        getDashboardObjectById: (id: number) => (id === self.id ? self : undefined),
        size: { width: 1200, height: 800 },
        async setDashboardObjectVisibilityAsync(map: Map<number, string>) {
          await delay(60);
          for (const [id, v] of map) if (id === self.id) self.isVisible = v !== 'hide';
        },
        /** As Tableau 2021.4+: floating objects only. The mock sizes the PixelPrint screens to show it. */
        async moveAndResizeDashboardObjectsAsync(updates: { dashboardObjectID: number; x: number; y: number; width: number; height: number }[]) {
          await delay(120);
          for (const u of updates) {
            if (u.dashboardObjectID !== self.id) continue;
            if (!self.isFloating) throw new Error('Only floating dashboard objects can be moved or resized');
            self.position = { x: u.x, y: u.y };
            self.size = { width: u.width, height: u.height };
            showMockFrame();
          }
        },
      },
    },
    settings: {
      get: (k: string) => settings[k],
      set: (k: string, val: string) => {
        settings[k] = val;
      },
      getAll: () => ({ ...settings }),
      saveAsync: async () => {
        localStorage.setItem(KEY, JSON.stringify(settings));
        return settings;
      },
      erase: (k: string) => {
        delete settings[k];
      },
    },
    ui: {
      displayDialogAsync: (url: string, payload: string, opts: { width?: number; height?: number; dialogStyle?: string }) =>
        new Promise<string>((resolve, reject) => {
          const overlay = document.createElement('div');
          overlay.style.cssText = 'position:fixed;inset:0;background:rgba(31,41,51,.45);z-index:100;display:grid;place-items:center';
          const frame = document.createElement('iframe');
          frame.src = url;
          frame.title = 'Configure report';
          // as Tableau: the suggested size, fitted to the screen; a "window" style popup the user can resize (drag its corner)
          const box = document.createElement('div');
          const resizable = (opts.dialogStyle ?? 'window') === 'window';
          box.style.cssText = `position:relative;width:min(${opts.width ?? 940}px,96vw);height:min(${opts.height ?? 720}px,94vh);border-radius:6px;background:#fff;box-shadow:0 10px 40px rgba(0,0,0,.3);overflow:hidden`;
          frame.style.cssText = 'display:block;width:100%;height:100%;border:0';
          box.appendChild(frame);
          if (resizable) {
            const grip = Object.assign(document.createElement('div'), { title: 'Drag to resize' });
            grip.style.cssText = 'position:absolute;right:0;bottom:0;width:18px;height:18px;cursor:nwse-resize;z-index:1;background:linear-gradient(135deg,transparent 50%,#9aa8b8 50%,#9aa8b8 60%,transparent 60%,transparent 70%,#9aa8b8 70%,#9aa8b8 80%,transparent 80%)';
            grip.addEventListener('pointerdown', (e) => {
              e.preventDefault();
              grip.setPointerCapture(e.pointerId);
              const start = { x: e.clientX, y: e.clientY, w: box.offsetWidth, h: box.offsetHeight };
              frame.style.pointerEvents = 'none';
              const move = (m: PointerEvent) => {
                // the box is centred: both edges move, so twice the pointer's travel
                box.style.width = `${Math.min(innerWidth, Math.max(360, start.w + 2 * (m.clientX - start.x)))}px`;
                box.style.height = `${Math.min(innerHeight, Math.max(240, start.h + 2 * (m.clientY - start.y)))}px`;
              };
              const up = () => {
                frame.style.pointerEvents = '';
                grip.removeEventListener('pointermove', move);
                grip.removeEventListener('pointerup', up);
              };
              grip.addEventListener('pointermove', move);
              grip.addEventListener('pointerup', up);
            });
            box.appendChild(grip);
          }
          overlay.appendChild(box);
          // as Tableau's window frame: a close button outside the page
          const x = Object.assign(document.createElement('button'), { type: 'button', textContent: '✕', title: 'Close (Tableau’s window button)' });
          x.style.cssText = 'position:absolute;top:8px;right:10px;width:30px;height:30px;border-radius:50%;border:0;background:#fff;cursor:pointer;font-size:14px;box-shadow:0 2px 8px rgba(0,0,0,.3)';
          x.addEventListener('click', () => (window as unknown as { __pixelprintMockDialog: Bridge }).__pixelprintMockDialog.cancel());
          overlay.appendChild(x);
          document.body.appendChild(overlay);
          (window as unknown as Record<string, unknown>).__pixelprintMockDialog = {
            payload,
            close: (result: string) => {
              overlay.remove();
              resolve(result);
            },
            cancel: () => {
              overlay.remove();
              reject(new Error('Dialog closed'));
            },
          };
        }),
      /** As Tableau: a popup closes itself with a result for its opener. */
      closeDialog: (result: string) => opener()?.close(result),
    },
  };
  // keep Tableau's enums (FilterType, TableauEventType, DialogStyle…) from the real library
  (window as unknown as { tableau: Record<string, unknown> }).tableau.extensions = extensions;
  // reset helper for testing: ?mock&reset clears the saved template
  if (params.has('reset')) {
    localStorage.removeItem(KEY);
    settings = {};
  }
  void configure;
  console.info(`[PixelPrint] MOCK Tableau (${mode} mode): development only`);
}
