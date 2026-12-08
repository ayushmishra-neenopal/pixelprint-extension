import type {} from '@tableau/extensions-api-types'; // declares the global `tableau`
import '../style.css';
import '../app/theme.css';
import { addBrandMark } from '../app/brandMark';
import { errorText, setStatus } from '../log';
import { cleanColumnName } from '../report/columns';
import { PRESETS, type FormatPreset } from '../report/formats';
import {
  DEFAULT_BRAND_COLOR,
  MAX_LOGO_CHARS,
  type FieldSetting,
  type NegativeStyle,
  type ReportTemplate,
  type ColumnSetting,
  type SheetSetting,
  type TotalKind,
  type ChartAgg,
  type ChartField,
  type ChartPlacement,
  type ChartSetting,
  type ChartType,
  type SeriesKind,
  type TimeGrain,
} from '../report/template';
import { COLOR_NAMES, defaultAgg, findColumn, isDateType, isNumberType, MAX_SPLIT_VALUES, splitColors, TABLEAU_10 } from '../charts/model';
import { suggestFromSpec, type Suggestion } from '../charts/suggest';
import { describeTableauVisual } from '../charts/tableauVisual';
import { NUMBER_OPS, STYLES, TEXT_OPS, type CondRule, type RuleOp, type StyleId } from '../report/conditional';
import {
  applyFix,
  localId,
  describeIssues,
  orphanLabel,
  SUGGEST_THRESHOLD,
  type CompatReport,
  type IssueLevel,
  type Orphan,
} from '../report/compat';
import type { ConfigureRequest, ConfigureResult } from './protocol';
import { sampleRequest } from './sample';
import { THEMES, type ReportThemeId } from '../report/theme';
import { matchPreset, presetSettingsOf, REPORT_PRESETS, type PresetSettings, type ReportPresetId } from '../report/reportPresets';
import { applyBrand } from '../ui/brand';
import { iconEl } from '../ui/icons';
import { renderProof, downloadSamplePdf } from './proof';
import { helpButton, helpForTab, setupHelp } from './help';

let request: ConfigureRequest;
let template: ReportTemplate;
let inTableau = true;

// Development (Phase 6): the panel's ?mock mode opens this page in an overlay iframe and
// passes the payload through window.__pixelprintMockDialog (src/dev/mockTableau.ts).
type MockBridge = { payload: string; close(result: string): void; cancel(): void };
const mockBridge = ((): MockBridge | null => {
  try {
    return window.parent !== window ? ((window.parent as unknown as { __pixelprintMockDialog?: MockBridge }).__pixelprintMockDialog ?? null) : null;
  } catch {
    return null; // cross-origin parent (Tableau): not the mock
  }
})();

async function start(): Promise<void> {
  addBrandMark(document.getElementById('brand')!);
  if (mockBridge) {
    request = JSON.parse(mockBridge.payload) as ConfigureRequest;
    // opened by a page (the mock, or the PixelPrint window, which shows Configure on top of itself)
    if (new URLSearchParams(location.search).has('mock')) setStatus('Mock dashboard (development)', 'warn');
    else setStatus('Ready', 'ok');
  } else {
    try {
      const payload = await tableau.extensions.initializeDialogAsync();
      request = JSON.parse(payload) as ConfigureRequest;
      setStatus('Ready', 'ok');
    } catch (err) {
      // Opened directly in a browser (development): use sample data so the form can be reviewed.
      inTableau = false;
      request = sampleRequest();
      setStatus(`Preview with sample data (${errorText(err).slice(0, 40)}…)`, 'warn');
    }
  }
  template = structuredClone(request.template);
  applyBrand(template.branding.color); // 6d: this window wears the report's colour
  render();
  renderThemes();
  renderPresets();
  setupTabs();
  if (request.only?.length) {
    // from the report builder: the rest lives in the builder now
    for (const t of TAB_IDS) document.getElementById(`tab-${t}`)!.hidden = !request.only.includes(t);
    showTab(request.only[0]);
  }
  // 6g: Help panel for the open tab, "?" on busy sections, "Start here" for a never-saved report
  setupHelp({ firstUse: !request.template.revision && !request.only, showTab: (t) => showTab(t) });
  // 6f: any edit may make the settings match a preset, or stop matching one
  document.addEventListener('change', updatePresetState);
  input('brand-color').addEventListener('input', () => applyBrand(input('brand-color').value.toUpperCase()));
  document.getElementById('proof-pdf')!.addEventListener('click', () => void downloadSamplePdf(request, readForm(structuredClone(template)), document.getElementById('proof-pdf') as HTMLButtonElement));
  document.getElementById('logo-file')!.addEventListener('change', (e) => void onLogoChosen(e.target as HTMLInputElement));
  document.getElementById('logo-remove')!.addEventListener('click', () => {
    template.branding.logo = '';
    renderLogo();
  });
  document.getElementById('color-reset')!.addEventListener('click', () => {
    input('brand-color').value = DEFAULT_BRAND_COLOR.toLowerCase();
    applyBrand(DEFAULT_BRAND_COLOR);
  });
  // 5d feedback: one click to remove the watermark (applies on Save, like every field)
  document.getElementById('watermark-clear')!.addEventListener('click', (e) => {
    e.preventDefault(); // the button sits inside the field's <label>
    input('watermark').value = '';
    input('watermark').focus();
  });
  document.getElementById('save')!.addEventListener('click', save);
  document.getElementById('cancel')!.addEventListener('click', () => close({ action: 'cancel' }));
}

// ---------- rendering ----------

function render(): void {
  const inv = request.inventory;
  input('title').value = template.title;
  input('title').placeholder = inv.dashboard;
  input('subtitle').value = template.subtitle;
  input('footer').value = template.footerText;
  input('show-all-filters').checked = template.showUnfilteredFilters;
  (document.getElementById('page-size') as HTMLSelectElement).value = template.pdf.pageSize;
  (document.getElementById('orientation') as HTMLSelectElement).value = template.pdf.orientation;
  input('brand-color').value = template.branding.color.toLowerCase();
  (document.getElementById('negatives') as HTMLSelectElement).value = template.negatives;
  input('negative-red').checked = !!template.negativeRed;
  input('zero-dash').checked = !!template.zeroDash;
  input('accounting-totals').checked = !!template.accountingTotals;
  input('cover-page').checked = !!template.coverPage;
  (document.getElementById('cover-note') as HTMLTextAreaElement).value = template.coverNote ?? '';
  input('contents').checked = !!template.contents;
  input('contents-groups').checked = template.contentsGroups ?? true;
  input('watermark').value = template.watermark ?? '';
  renderLogo();

  renderFixes();
  renderSheets();
  renderFields();
  document.getElementById('revision')!.textContent = template.revision
    ? `Template revision ${template.revision}, saved ${new Date(template.savedAt).toLocaleString()}`
    : 'Not saved yet: using defaults';
}

function renderFields(): void {
  const inv = request.inventory;
  renderFieldTable(
    'filters',
    inv.filters.map((f) => ({ key: f.field, hint: `filters: ${f.sheets.join(', ')}` })),
    template.filters,
    'Show',
  );
  renderFieldTable(
    'parameters',
    inv.parameters.map((p) => ({ key: p.name, hint: `current value: ${p.value}` })),
    template.parameters,
    'Show',
  );
}

// ---------- Fix mapping (compatibility check, 4d) ----------

const fixes = new Map<string, string>(); // orphan key → dashboard item it was re-pointed to
let fixReport: CompatReport; // orphans + automatic renames; grows when a sheet fix turns up column orphans

const LEVEL_TEXT: Record<IssueLevel, string> = { error: '✖ Blocks export', warn: '⚠ Settings lost', info: 'ℹ Nothing lost' };

function renderFixes(): void {
  fixReport ??= structuredClone(request.report);
  const section = document.getElementById('fix-section')!;
  const auto = describeIssues({ orphans: [], renamed: fixReport.renamed, typeChanges: fixReport.typeChanges });
  section.hidden = fixReport.orphans.length === 0 && auto.length === 0;
  section.className = fixReport.orphans.some((o) => o.level === 'error' && !fixes.has(o.key))
    ? 'compat is-error'
    : fixReport.orphans.some((o) => o.level === 'warn' && !fixes.has(o.key)) || auto.some((i) => i.level === 'warn')
      ? 'compat is-warn'
      : 'compat';

  const table = document.getElementById('fixes')!;
  table.replaceChildren();
  table.hidden = fixReport.orphans.length === 0;
  if (fixReport.orphans.length) table.appendChild(header(['', 'Not found on this dashboard', 'Fix']));
  for (const o of fixReport.orphans) {
    const tr = document.createElement('tr');
    const level = Object.assign(document.createElement('td'), {
      className: `level ${fixes.has(o.key) ? 'info' : o.level}`,
      textContent: fixes.has(o.key) ? '✓' : LEVEL_TEXT[o.level],
    });
    // 5c-5: say when the chart draws the column, since re-pointing it also repairs the chart
    const what = Object.assign(document.createElement('td'), { textContent: `${orphanLabel(o)}${o.chart ? ' · used by the chart' : ''}` });
    const fix = document.createElement('td');
    const target = fixes.get(o.key);
    if (target) {
      fix.appendChild(Object.assign(document.createElement('span'), { className: 'done', textContent: `Re-pointed to "${target}" (settings kept)` }));
    } else {
      fix.appendChild(fixSelect(o));
    }
    tr.append(level, what, fix);
    table.appendChild(tr);
  }
  document.getElementById('auto-fixes')!.replaceChildren(
    ...auto.map((i) => Object.assign(document.createElement('li'), { className: i.level, textContent: i.text })),
  );
}

/** Choices for one orphan: remove (default) or one of the unmatched items of the same kind. */
function fixSelect(o: Orphan): HTMLSelectElement {
  // An item already picked for another orphan of the same kind (and sheet) can't be picked twice.
  const taken = new Set(fixReport.orphans.filter((x) => x.kind === o.kind && x.sheet === o.sheet && fixes.has(x.key)).map((x) => fixes.get(x.key)));
  const select = document.createElement('select');
  select.appendChild(Object.assign(document.createElement('option'), { value: '', textContent: 'Remove from template' }));
  o.candidates
    .filter((c) => !taken.has(c.name))
    .forEach((c, i) => {
      const match = c.score >= SUGGEST_THRESHOLD ? ` (${Math.round(c.score * 100)}% similar${i === 0 ? ', suggested' : ''})` : '';
      select.appendChild(Object.assign(document.createElement('option'), { value: c.name, textContent: `→ ${c.name}${match}` }));
    });
  select.disabled = select.options.length === 1;
  select.title = select.disabled ? 'Nothing on the dashboard is free to take its place' : 'Pick the new name to keep its settings';
  select.addEventListener('change', () => {
    if (!select.value) return;
    const found = applyFix(template, request.inventory, o, select.value);
    fixes.set(o.key, select.value);
    fixReport.orphans.push(...found.orphans);
    fixReport.renamed.push(...found.renamed);
    fixReport.typeChanges.push(...found.typeChanges);
    renderFixes();
    renderSheets();
    renderFields();
  });
  return select;
}

const expanded = new Set<string>(); // sheets whose column editor is open

function renderSheets(): void {
  const types = new Map(request.inventory.sheets.map((s) => [s.name, new Map(s.columns.map((c) => [c.name, c.dataType]))]));
  const table = document.getElementById('sheets')!;
  table.replaceChildren(header(['', 'Include', 'Worksheet', 'Title in report', 'Columns', 'Order'], { Columns: 'columns' }));
  template.sheets.forEach((s, i) => {
    const tr = document.createElement('tr');
    tr.dataset.dragGroup = 'sheets';
    const include = checkbox(s.include, (v) => (s.include = v));
    const name = Object.assign(document.createElement('td'), { textContent: s.name });
    const title = text(s.title, s.name, (v) => (s.title = v));
    const shown = s.columns.filter((c) => c.show).length;
    const hasChart = !!s.chart && s.chart.placement !== 'none';
    const toggle = Object.assign(document.createElement('button'), {
      type: 'button',
      className: 'small',
      textContent: `${expanded.has(s.name) ? '▾' : '▸'} ${shown}/${s.columns.length}${hasChart ? ' · chart' : ''}`,
      title: 'Show, rename, reorder and format this sheet’s columns; add a chart',
      disabled: s.columns.length === 0,
    });
    toggle.addEventListener('click', () => {
      if (expanded.has(s.name)) expanded.delete(s.name);
      else expanded.add(s.name);
      renderSheets();
    });
    const order = document.createElement('td');
    order.append(
      moveButton('▲', i === 0, () => move(i, -1)),
      moveButton('▼', i === template.sheets.length - 1, () => move(i, 1)),
    );
    const handle = dragHandle('sheets', i, (from, to) => {
      moveItem(template.sheets, from, to);
      renderSheets();
    });
    tr.append(handle, cell(include), name, cell(title), cell(toggle), order);
    table.appendChild(tr);

    if (expanded.has(s.name)) {
      const detail = document.createElement('tr');
      const td = Object.assign(document.createElement('td'), { colSpan: 6, className: 'columns-cell' });
      td.appendChild(columnEditor(s, types.get(s.name) ?? new Map()));
      detail.appendChild(td);
      table.appendChild(detail);
    }
  });
}

const TOTAL_CHOICES: Array<[TotalKind, string]> = [
  ['none', '—'],
  ['sum', 'Sum'],
  ['avg', 'Average'],
  ['min', 'Min'],
  ['max', 'Max'],
  ['count', 'Count'],
];

/**
 * Per-column settings of one sheet: show, label, format override, currency symbol,
 * grouping and totals (5a), order. Sheet-level layout options sit above the table.
 */
function columnEditor(s: SheetSetting, types: Map<string, string>): HTMLElement {
  const wrap = document.createElement('div');
  const grouped = s.columns.some((c) => c.group);
  const options = Object.assign(document.createElement('div'), { className: 'layout-options' });
  const form = s.layout === 'form';
  // 5f: Table (one row per line) or Form (one label/value block per row)
  const layout = select(
    [
      ['table', 'Table'],
      ['form', 'Form (label: value blocks)'],
    ],
    s.layout ?? 'table',
    (v) => {
      s.layout = v as SheetSetting['layout'];
      renderSheets();
    },
  );
  layout.title = 'Form: each row becomes a block of "Label: value" pairs, like a card or a statement header';
  options.append(Object.assign(document.createElement('span'), { className: 'hint', textContent: 'Layout:' }), layout, helpButton('layout', 'Layout'));
  if (form) {
    const perLine = select(
      [
        ['1', '1 pair per line'],
        ['2', '2 pairs per line'],
        ['3', '3 pairs per line'],
      ],
      String(s.formPerLine ?? 2),
      (v) => (s.formPerLine = Number(v) as 1 | 2 | 3),
    );
    const titleCol = select(
      [['', 'Record title: none'], ...s.columns.filter((c) => !c.group).map((c): [string, string] => [c.name, `Record title: ${c.label.trim() || cleanColumnName(c.name)}`])],
      s.columns.find((c) => c.recordTitle)?.name ?? '',
      (v) => s.columns.forEach((c) => (c.recordTitle = c.name === v && !!v)),
    );
    titleCol.title = "This column's value becomes each block's heading (it isn't repeated as a field)";
    const pageBreak = checkbox(!!s.formPageBreak, (v) => (s.formPageBreak = v));
    options.append(perLine, titleCol, labelled(pageBreak, 'One record per page / slide', ''));
  } else {
    const pageBreak = checkbox(!!s.pageBreakPerGroup, (v) => (s.pageBreakPerGroup = v));
    pageBreak.disabled = !grouped;
    const grand = checkbox(s.grandTotal ?? true, (v) => (s.grandTotal = v));
    options.append(
      labelled(pageBreak, 'New page per group (PDF)', grouped ? '' : 'Tick "Group" on a column first'),
      labelled(grand, 'Grand total row', 'Shown when at least one column has a total'),
    );
  }
  wrap.appendChild(options);
  wrap.appendChild(chartEditor(s, types)); // 5c

  const t = document.createElement('table');
  t.className = 'grid-table nested';
  wrap.appendChild(t);
  t.appendChild(header(['', 'Show', 'Tableau field', 'Label in report', 'Format', 'Symbol', 'Group', 'Total', 'Rules', 'Order'], { Format: 'format', Group: 'group', Total: 'total', Rules: 'rules' }));
  s.columns.forEach((c, i) => {
    const dataType = types.get(c.name) ?? 'string';
    const kind = dataType === 'int' || dataType === 'float' ? 'number' : dataType.startsWith('date') ? 'date' : 'other';
    const tr = document.createElement('tr');
    tr.dataset.dragGroup = `columns:${s.name}`;
    const name = Object.assign(document.createElement('td'), { textContent: c.name, title: `type: ${dataType}` });

    const format = document.createElement('select');
    for (const p of PRESETS.filter((x) => x.kind === 'any' || x.kind === kind)) {
      format.appendChild(Object.assign(document.createElement('option'), { value: p.id, textContent: p.label }));
    }
    format.value = PRESETS.some((p) => p.id === c.format && (p.kind === 'any' || p.kind === kind)) ? c.format : 'auto';
    format.disabled = kind === 'other';
    const symbol = text(c.symbol, '$', (v) => (c.symbol = v || '$'));
    symbol.className = 'symbol';
    symbol.disabled = !c.format.startsWith('cur');
    format.addEventListener('change', () => {
      c.format = format.value as FormatPreset;
      symbol.disabled = !c.format.startsWith('cur');
    });

    // Group: one column per sheet (ticking one unticks the others); shown as a band, not a column.
    const group = checkbox(!!c.group, (v) => {
      s.columns.forEach((x) => (x.group = false));
      c.group = v;
      if (v) c.total = 'none';
      if (!v) s.pageBreakPerGroup = false;
      renderSheets();
    });
    group.title = 'Group the report by this column: a band per value, with subtotals';
    const total = document.createElement('select');
    for (const [value, textContent] of TOTAL_CHOICES) total.appendChild(Object.assign(document.createElement('option'), { value, textContent }));
    total.value = c.total ?? 'none';
    total.disabled = kind !== 'number' || !!c.group || form; // 5f: totals don't apply to Form blocks
    total.title = kind === 'number' ? 'Subtotal per group and grand total' : 'Totals need a number column';
    total.addEventListener('change', () => (c.total = total.value as TotalKind));

    const order = document.createElement('td');
    order.append(
      moveButton('▲', i === 0, () => moveColumn(s, i, -1)),
      moveButton('▼', i === s.columns.length - 1, () => moveColumn(s, i, 1)),
    );
    tr.append(
      dragHandle(`columns:${s.name}`, i, (from, to) => {
        moveItem(s.columns, from, to);
        renderSheets();
      }),
      cell(checkbox(c.show, (v) => (c.show = v))),
      name,
      cell(text(c.label, cleanColumnName(c.name), (v) => (c.label = v))),
      cell(format),
      cell(symbol),
      cell(group),
      cell(total),
      cell(rulesToggle(s, c, kind)),
      order,
    );
    t.appendChild(tr);

    // 5b: the column's conditional-formatting rules, under its row when opened
    if (rulesOpen.has(ruleKey(s, c))) {
      const detail = document.createElement('tr');
      const td = Object.assign(document.createElement('td'), { colSpan: 10, className: 'rules-cell' });
      td.appendChild(rulesEditor(c, kind === 'number' ? 'number' : 'text'));
      detail.appendChild(td);
      t.appendChild(detail);
    }
  });
  return wrap;
}

// ---------- chart (5c) ----------

const PLACEMENTS: Array<[ChartPlacement, string]> = [
  ['none', 'No chart'],
  ['above', 'Chart above the table'],
  ['below', 'Chart below the table'],
  ['only', 'Chart only (no table)'],
];
const SOURCES: Array<['pixelprint' | 'tableau', string]> = [
  ['pixelprint', 'New chart (set it up here)'],
  ['tableau', 'Tableau visual from the sheet'],
];
const CHART_TYPES: Array<[ChartType, string]> = [
  ['column', 'Columns'],
  ['bar', 'Horizontal bars'],
  ['line', 'Lines'],
  ['area', 'Areas'],
  ['combo', 'Combo (choose per measure)'],
];
const GRAINS: Array<[TimeGrain, string]> = [
  ['none', 'Each date'],
  ['week', 'By week'],
  ['month', 'By month'],
  ['quarter', 'By quarter'],
  ['year', 'By year'],
];
const AGGS: Array<[ChartAgg, string]> = [
  ['sum', 'Total (for flows)'],
  ['last', 'Last day (for balances)'],
  ['avg', 'Average'],
  ['min', 'Lowest'],
  ['max', 'Highest'],
];
const KINDS: Array<[SeriesKind, string]> = [
  ['column', 'Columns'],
  ['line', 'Line'],
  ['area', 'Area'],
];
const HEIGHTS: Array<[ChartSetting['height'], string]> = [
  ['S', 'Small'],
  ['M', 'Medium'],
  ['L', 'Large'],
];
const COLOURS: Array<[string, string]> = [['', 'Automatic'], ['brand', 'Brand colour'], ...TABLEAU_10.map((hex, i): [string, string] => [hex, COLOR_NAMES[i]])];

const sameField = (f: ChartField | undefined, c: ColumnSetting) => !!f && (f.name === c.name || (!!f.id && !!c.id && localId(f.id) === localId(c.id)));
const fieldOf = (c: ColumnSetting): ChartField => ({ name: c.name, id: c.id });
const columnLabel = (c: ColumnSetting) => c.label.trim() || cleanColumnName(c.name);

/** 5c-5: what "Suggest from the sheet" read, shown under the Chart box until the next change of sheet. */
const suggested = new Map<string, string>();

/** 5c-5: a chart like the Tableau sheet, from its design (Rows, Columns, Marks cards), if it is a chart. */
function suggestFromSheet(s: SheetSetting, types: Map<string, string>): Suggestion | undefined {
  const spec = request.specs?.[s.name];
  if (!spec) return undefined;
  const columns = s.columns.map((c) => ({ name: c.name, id: c.id, dataType: types.get(c.name) ?? c.dataType ?? 'string' }));
  return suggestFromSpec(spec, columns, request.chartSamples?.[s.name] ?? request.samples?.[s.name]);
}

/** A first chart for a sheet: dates (else the first text column) across, the first measure up. */
function suggestChart(s: SheetSetting, types: Map<string, string>): ChartSetting {
  // 5c-5: the sheet's own design first
  const fromSheet = suggestFromSheet(s, types);
  if (fromSheet) {
    suggested.set(s.name, fromSheet.why.join('; '));
    return fromSheet.chart;
  }
  const type = (c: ColumnSetting) => types.get(c.name) ?? c.dataType ?? 'string';
  const dims = s.columns.filter((c) => !isNumberType(type(c)) && c.name !== 'Measure Names');
  const x = dims.find((c) => isDateType(type(c))) ?? dims[0];
  const measure = s.columns.find((c) => isNumberType(type(c)) && type(c) === 'float') ?? s.columns.find((c) => isNumberType(type(c)));
  const onDates = !!x && isDateType(type(x));
  return {
    placement: 'above',
    type: onDates ? 'line' : 'column',
    x: x ? fieldOf(x) : undefined,
    series: measure ? [{ ...fieldOf(measure), kind: onDates ? 'line' : 'column', axis: 'left', agg: defaultAgg(measure.name) }] : [],
    grain: 'none',
    height: 'M',
    title: '',
    legend: true,
    labels: false,
  };
}

/**
 * The sheet's chart: where it goes, its type, the x axis, an optional split, the time grain,
 * and which measures it draws (how each is drawn, on which axis, how rows on the same point
 * are combined, its colour). Drawn from the sheet's data by PixelPrint (doc 22).
 */
function chartEditor(s: SheetSetting, types: Map<string, string>): HTMLElement {
  const box = Object.assign(document.createElement('div'), { className: 'chart-box' });
  const type = (c: ColumnSetting) => types.get(c.name) ?? c.dataType ?? 'string';
  const chart = s.chart;
  // a field renamed in Tableau keeps its id: follow it, so the chart doesn't lose it (4d)
  if (chart) {
    for (const f of [chart.x, chart.splitBy, chart.panelBy, ...chart.series]) {
      const c = f && s.columns.find((col) => sameField(f, col));
      if (f && c && f.name !== c.name) Object.assign(f, fieldOf(c));
    }
  }

  const head = Object.assign(document.createElement('div'), { className: 'layout-options' });
  const placement = select(PLACEMENTS, chart?.placement ?? 'none', (v) => {
    if (v !== 'none' && !s.chart) s.chart = suggestChart(s, types);
    if (s.chart) s.chart.placement = v as ChartPlacement;
    renderSheets();
  });
  placement.title = 'PixelPrint draws the chart again from the data this sheet sends: in the PDF, PowerPoint, Word and Excel';
  head.append(Object.assign(document.createElement('span'), { className: 'hint', textContent: 'Chart:' }), placement);
  // where the chart comes from: set up here, or the sheet's own Tableau visual (read when exporting)
  const fromTableau = chart?.source === 'tableau';
  if (chart && chart.placement !== 'none') {
    const source = select(SOURCES, chart.source ?? 'pixelprint', (v) => {
      chart.source = v === 'tableau' ? 'tableau' : undefined;
      renderSheets();
    });
    source.title =
      'Tableau visual from the sheet: the export uses the sheet’s own visual instead of a new chart. Bars, lines and areas become editable charts in PowerPoint, Word and Excel; any other visual (pie, scatter, map …) is drawn by Tableau and goes in as a picture.';
    head.appendChild(source);
  }
  // 5c-5: rebuild the setting from how the sheet is built in Tableau
  if (request.specs?.[s.name] && !fromTableau) {
    const suggest = Object.assign(document.createElement('button'), { type: 'button', className: 'small', textContent: 'Suggest from the sheet' });
    suggest.title = "Fill in the chart from how this sheet is built in Tableau: what's on Rows and Columns, each measure's mark type, the colour field";
    suggest.addEventListener('click', () => {
      const found = suggestFromSheet(s, types);
      if (!found) {
        suggested.set(s.name, "This sheet isn't a chart PixelPrint can draw (no measure along an axis, e.g. a text table). To add a chart anyway, pick where it goes and set it by hand.");
      } else {
        s.chart = { ...found.chart, placement: chart && chart.placement !== 'none' ? chart.placement : 'above', height: chart?.height ?? found.chart.height, colors: chart?.colors };
        suggested.set(s.name, found.why.join('; '));
      }
      renderSheets();
    });
    head.appendChild(suggest);
  }
  head.appendChild(helpButton('chart', 'Chart'));
  box.appendChild(head);
  if (!chart || chart.placement === 'none') {
    box.classList.add('is-off');
    const said = suggested.get(s.name);
    if (said?.startsWith("This sheet isn't")) box.appendChild(Object.assign(document.createElement('p'), { className: 'hint warn', textContent: said }));
    return box;
  }
  if (fromTableau) {
    // the sheet's own visual: what the export will do with it, then only the size and title
    const columns = s.columns.map((c) => ({ name: c.name, id: c.id, dataType: type(c) }));
    const what = describeTableauVisual(request.specs?.[s.name], columns, request.chartSamples?.[s.name] ?? request.samples?.[s.name]);
    box.appendChild(Object.assign(document.createElement('p'), { className: what.startsWith("Tableau didn't") ? 'hint warn' : 'hint suggested', textContent: what }));
    const row = Object.assign(document.createElement('div'), { className: 'layout-options' });
    const heightSel = select(HEIGHTS, chart.height, (v) => (chart.height = v as ChartSetting['height']));
    heightSel.title = 'How tall the chart is in the PDF, PowerPoint, Word and Excel';
    const title = text(chart.title ?? '', 'Automatic title (the sheet’s name)', (v) => (chart.title = v));
    title.className = 'chart-title-input';
    row.append(Object.assign(document.createElement('span'), { className: 'hint', textContent: 'Height:' }), heightSel, title);
    box.appendChild(row);
    return box;
  }
  const said = suggested.get(s.name);
  if (said) {
    box.appendChild(
      Object.assign(document.createElement('p'), {
        className: said.startsWith("This sheet isn't") ? 'hint warn' : 'hint suggested',
        textContent: said.startsWith("This sheet isn't") ? said : `From the sheet: ${said}. Check "Rows on the same point" for each measure.`,
      }),
    );
  }

  // ---- what the chart shows ----
  const dims = s.columns.filter((c) => type(c) !== 'float');
  const xCol = s.columns.find((c) => sameField(chart.x, c));
  const xIsDate = !!xCol && isDateType(type(xCol));
  const typeSel = select(CHART_TYPES, chart.type, (v) => {
    chart.type = v as ChartType;
    renderSheets(); // shows/hides the per-measure "Draw as" choice
  });
  const xSel = select(
    [['', 'X axis: choose…'], ...dims.map((c): [string, string] => [c.name, `X axis: ${columnLabel(c)}${isDateType(type(c)) ? ' (date)' : ''}`])],
    xCol?.name ?? '',
    (v) => {
      const c = s.columns.find((col) => col.name === v);
      chart.x = c ? fieldOf(c) : undefined;
      if (c && chart.splitBy && sameField(chart.splitBy, c)) chart.splitBy = undefined;
      if (c && chart.panelBy && sameField(chart.panelBy, c)) chart.panelBy = undefined;
      renderSheets();
    },
  );
  const splits = s.columns.filter((c) => !isNumberType(type(c)) && !isDateType(type(c)) && !sameField(chart.x, c));
  const splitSel = select(
    [['', 'Split by: nothing'], ...splits.map((c): [string, string] => [c.name, `Split by: ${columnLabel(c)}`])],
    s.columns.find((c) => sameField(chart.splitBy, c))?.name ?? '',
    (v) => {
      const c = s.columns.find((col) => col.name === v);
      chart.splitBy = c ? fieldOf(c) : undefined;
      chart.colors = undefined; // another field: its values get colours of their own on Save (5c-5)
      if (c && chart.panelBy && sameField(chart.panelBy, c)) chart.panelBy = undefined;
      renderSheets();
    },
  );
  splitSel.title = 'One series per value (e.g. one line per currency), each value always in the same colour. Over 25 values: the 24 largest, the rest as "Other"';
  // 5c-5: small multiples
  const panels = s.columns.filter((c) => !isNumberType(type(c)) && !isDateType(type(c)) && !sameField(chart.x, c) && !sameField(chart.splitBy, c));
  const panelSel = select(
    [['', 'One chart for all'], ...panels.map((c): [string, string] => [c.name, `One chart per ${columnLabel(c)}`])],
    s.columns.find((c) => sameField(chart.panelBy, c))?.name ?? '',
    (v) => {
      const c = s.columns.find((col) => col.name === v);
      chart.panelBy = c ? fieldOf(c) : undefined;
      renderSheets();
    },
  );
  panelSel.title = 'Small multiples: a small chart for each value (e.g. per currency), as Tableau draws a dimension on Rows. Over 12 values: the 11 largest and "Other"';
  const scaleSel = select(
    [
      ['same', 'Same scale'],
      ['own', 'Own scale each'],
    ],
    chart.panelScale ?? 'same',
    (v) => (chart.panelScale = v === 'own' ? 'own' : undefined),
  );
  scaleSel.hidden = !chart.panelBy;
  scaleSel.title = "Same scale compares the charts with each other (Tableau's default). Own scale shows each one's detail, e.g. amounts in different currencies";
  const grainSel = select(GRAINS, xIsDate ? chart.grain : 'none', (v) => (chart.grain = v as TimeGrain));
  grainSel.disabled = !xIsDate;
  grainSel.title = xIsDate ? 'Group the dates into weeks, months, quarters or years' : 'For a date on the x axis';
  const heightSel = select(HEIGHTS, chart.height, (v) => (chart.height = v as ChartSetting['height']));
  heightSel.title = 'Small ≈ 5.5 cm, Medium ≈ 7.5 cm, Large ≈ 10.5 cm high; on a full first page it shrinks to fit under the filters';
  const row1 = Object.assign(document.createElement('div'), { className: 'layout-options' });
  row1.append(typeSel, xSel, splitSel, panelSel, scaleSel, grainSel, Object.assign(document.createElement('span'), { className: 'hint', textContent: chart.panelBy ? 'Each chart:' : 'Height:' }), heightSel);

  const title = text(chart.title ?? '', 'Automatic title, e.g. "Balance by date"', (v) => (chart.title = v));
  title.className = 'chart-title-input';
  const row2 = Object.assign(document.createElement('div'), { className: 'layout-options' });
  row2.append(
    Object.assign(document.createElement('span'), { className: 'hint', textContent: 'Title:' }),
    title,
    labelled(checkbox(chart.legend, (v) => (chart.legend = v)), 'Legend', 'Shown when the chart has more than one series'),
    labelled(checkbox(chart.labels, (v) => (chart.labels = v)), 'Value labels', 'Short numbers on the marks ($1.45M); labels that would overlap are left out'),
    labelled(checkbox(!!chart.stacked, (v) => (chart.stacked = v)), 'Stacked', 'Columns of a split (colour per value) stacked on top of each other, as Tableau stacks bars by colour'),
  );
  box.append(row1, row2);

  // ---- the measures ----
  const measures = s.columns.filter((c) => isNumberType(type(c)) && !sameField(chart.x, c));
  const t = Object.assign(document.createElement('table'), { className: 'grid-table nested chart-measures' });
  t.appendChild(header(['On chart', 'Measure', 'Draw as', 'Axis', 'Rows on the same point', 'Colour'], { 'Rows on the same point': 'agg' }));
  const position = (f: ChartField) => s.columns.findIndex((c) => sameField(f, c));
  for (const c of measures) {
    const on = chart.series.find((x) => sameField(x, c));
    const tr = document.createElement('tr');
    const tick = checkbox(!!on, (v) => {
      if (v) {
        chart.series.push({ ...fieldOf(c), kind: chart.type === 'combo' ? (chart.series.length ? 'line' : 'column') : chart.type === 'bar' ? 'column' : (chart.type as SeriesKind), axis: 'left', agg: defaultAgg(c.name) });
        chart.series.sort((a, b) => position(a) - position(b)); // the columns' order
      } else chart.series = chart.series.filter((x) => !sameField(x, c));
      renderSheets();
    });
    const kind = select(KINDS, on?.kind ?? 'column', (v) => on && (on.kind = v as SeriesKind));
    kind.disabled = !on || chart.type !== 'combo';
    kind.title = chart.type === 'combo' ? 'How this measure is drawn' : 'Pick "Combo" as the chart type to mix columns, lines and areas';
    const axis = select(
      [
        ['left', 'Left'],
        ['right', 'Right (second axis)'],
      ],
      on?.axis ?? 'left',
      (v) => on && (on.axis = v as 'left' | 'right'),
    );
    axis.disabled = !on || chart.type === 'bar';
    axis.title = 'A second axis on the right, for a measure on another scale (e.g. daily change next to a balance)';
    const agg = select(AGGS, on?.agg ?? defaultAgg(c.name), (v) => on && (on.agg = v as ChartAgg));
    agg.disabled = !on;
    agg.title = 'When several rows fall on one point (same date or period, same split value): a flow adds them all up; a balance adds up the rows of the LAST day only';
    const colour = select(COLOURS, on?.color ?? '', (v) => on && (on.color = v || undefined));
    colour.disabled = !on;
    colour.title = 'Used when the chart is not split (a split colours each value)';
    tr.append(cell(tick), Object.assign(document.createElement('td'), { textContent: columnLabel(c), title: c.name }), cell(kind), cell(axis), cell(agg), cell(colour));
    t.appendChild(tr);
  }
  if (measures.length === 0) {
    const tr = document.createElement('tr');
    tr.appendChild(Object.assign(document.createElement('td'), { colSpan: 6, className: 'muted', textContent: 'This sheet has no number column to draw.' }));
    t.appendChild(tr);
  }
  box.appendChild(t);
  const problems = [
    !chart.x ? 'Choose the x axis.' : '',
    chart.series.length === 0 ? 'Tick at least one measure.' : '',
  ].filter(Boolean);
  box.appendChild(
    Object.assign(document.createElement('p'), {
      className: problems.length ? 'hint warn' : 'hint',
      textContent: problems.length
        ? `${problems.join(' ')} Until then the PDF prints the table without a chart.`
        : "PixelPrint redraws the chart from this sheet's data, so Tableau's own colours, reference lines and formatting aren't copied. It shows in the PDF, the panel preview and the Proof, and as an editable chart in PowerPoint and Word (right-click → Edit Data) and Excel (on its own tab, over the numbers it draws).",
    }),
  );
  return box;
}

// ---------- conditional formatting rules (5b) ----------

const rulesOpen = new Set<string>(); // "sheet::column" whose rules editor is open
const ruleKey = (s: SheetSetting, c: ColumnSetting) => `${s.name}::${c.name}`;

function rulesToggle(s: SheetSetting, c: ColumnSetting, kind: string): HTMLButtonElement {
  const n = c.rules?.length ?? 0;
  const open = rulesOpen.has(ruleKey(s, c));
  const b = Object.assign(document.createElement('button'), {
    type: 'button',
    className: n ? 'small primary' : 'small',
    textContent: `${open ? '▾' : '▸'} ${n || '+'}`,
    title: kind === 'date' ? 'Rules are for number and text columns' : 'Colour cells or whole rows when a condition is met',
    disabled: kind === 'date',
  });
  b.addEventListener('click', () => {
    if (open) rulesOpen.delete(ruleKey(s, c));
    else rulesOpen.add(ruleKey(s, c));
    renderSheets();
  });
  return b;
}

function rulesEditor(c: ColumnSetting, kind: 'number' | 'text'): HTMLElement {
  const wrap = document.createElement('div');
  const ops = kind === 'number' ? NUMBER_OPS : TEXT_OPS;
  const rules = (c.rules ??= []);
  rules.forEach((r, i) => {
    const line = Object.assign(document.createElement('div'), { className: 'rule-line' });
    const op = select(ops, r.op, (v) => {
      r.op = v as RuleOp;
      renderSheets(); // shows/hides the value fields
    });
    const value = text(r.value, kind === 'number' ? '0' : 'text', (v) => (r.value = v));
    value.className = 'rule-value';
    value.hidden = r.op === 'blank';
    const value2 = text(r.value2 ?? '', '1000', (v) => (r.value2 = v));
    value2.className = 'rule-value';
    value2.hidden = r.op !== 'between';
    const sample = Object.assign(document.createElement('span'), { className: 'rule-sample', textContent: 'Aa 1,234' });
    const paint = () => {
      const st = STYLES[r.style].style;
      sample.style.color = st.color ?? '';
      sample.style.background = st.fill ?? '';
      sample.style.fontWeight = st.bold ? '700' : '';
    };
    const style = select(Object.entries(STYLES).map(([id, v]) => [id, v.label]), r.style, (v) => {
      r.style = v as StyleId;
      paint();
    });
    paint();
    const scope = select([['cell', 'this cell'], ['row', 'whole row']], r.scope, (v) => (r.scope = v as CondRule['scope']));
    const remove = moveButton('✕', false, () => {
      rules.splice(i, 1);
      renderSheets();
    });
    remove.title = 'Remove this rule';
    line.append(
      Object.assign(document.createElement('span'), { className: 'hint', textContent: i === 0 ? 'If value' : 'else if' }),
      op,
      value,
      ...(r.op === 'between' ? [Object.assign(document.createElement('span'), { className: 'hint', textContent: 'and' }), value2] : []),
      Object.assign(document.createElement('span'), { className: 'hint', textContent: '→' }),
      style,
      sample,
      Object.assign(document.createElement('span'), { className: 'hint', textContent: 'on' }),
      scope,
      remove,
    );
    wrap.appendChild(line);
  });
  const add = Object.assign(document.createElement('button'), { type: 'button', className: 'small', textContent: '+ Add rule' });
  add.addEventListener('click', () => {
    rules.push(kind === 'number' ? { op: 'lt', value: '0', style: 'red', scope: 'cell' } : { op: 'equals', value: '', style: 'amber-fill', scope: 'row' });
    renderSheets();
  });
  const help = Object.assign(document.createElement('span'), {
    className: 'hint',
    textContent: ' The first matching rule wins. Empty cells match only "is blank". Cell rules also colour this column\'s totals.',
  });
  const foot = document.createElement('div');
  foot.append(add, help);
  wrap.appendChild(foot);
  return wrap;
}

function select(options: Array<[string, string]> | Array<readonly [string, string]>, value: string, onChange: (v: string) => void): HTMLSelectElement {
  const s = document.createElement('select');
  for (const [v, label] of options) s.appendChild(Object.assign(document.createElement('option'), { value: v, textContent: label }));
  s.value = value;
  s.addEventListener('change', () => onChange(s.value));
  return s;
}

function labelled(input: HTMLInputElement, text: string, title: string): HTMLLabelElement {
  const label = Object.assign(document.createElement('label'), { className: 'inline', title });
  label.append(input, document.createTextNode(text));
  return label;
}

function moveColumn(s: SheetSetting, index: number, delta: number): void {
  const target = index + delta;
  [s.columns[index], s.columns[target]] = [s.columns[target], s.columns[index]];
  renderSheets();
}

function renderFieldTable(id: string, items: Array<{ key: string; hint: string }>, settings: Record<string, FieldSetting>, showLabel: string): void {
  const table = document.getElementById(id)!;
  if (items.length === 0) {
    table.replaceChildren(Object.assign(document.createElement('tr'), { innerHTML: '<td class="muted">None on this dashboard</td>' }));
    return;
  }
  table.replaceChildren(header([showLabel, 'Tableau name', 'Label in report']));
  for (const item of items) {
    const setting = (settings[item.key] ??= { show: true, label: '' });
    const tr = document.createElement('tr');
    const name = Object.assign(document.createElement('td'), { textContent: item.key });
    name.title = item.hint;
    tr.append(
      cell(checkbox(setting.show, (v) => (setting.show = v))),
      name,
      cell(text(setting.label, cleanColumnName(item.key), (v) => (setting.label = v))),
    );
    table.appendChild(tr);
  }
}

function renderLogo(): void {
  const img = document.getElementById('logo-preview') as HTMLImageElement;
  const has = template.branding.logo !== '';
  img.hidden = !has;
  if (has) img.src = template.branding.logo;
  document.getElementById('logo-placeholder')!.hidden = has;
  (document.getElementById('logo-remove') as HTMLButtonElement).disabled = !has;
  document.getElementById('logo-info')!.textContent = has ? `${Math.round(template.branding.logo.length / 1024)} KB stored in the workbook` : '';
}

const LOGO_MAX_W = 600;
const LOGO_MAX_H = 200;

/**
 * Shrink the chosen image to fit 600 × 200 px and store it as a JPEG on white: small enough
 * for workbook settings, and pdfmake embeds JPEGs without the slow alpha-channel path.
 */
async function onLogoChosen(field: HTMLInputElement): Promise<void> {
  const file = field.files?.[0];
  field.value = ''; // allow choosing the same file again
  if (!file) return;
  try {
    const bitmap = await createImageBitmap(file);
    const scale = Math.min(1, LOGO_MAX_W / bitmap.width, LOGO_MAX_H / bitmap.height);
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(bitmap.width * scale));
    canvas.height = Math.max(1, Math.round(bitmap.height * scale));
    const g = canvas.getContext('2d')!;
    g.fillStyle = '#FFFFFF';
    g.fillRect(0, 0, canvas.width, canvas.height);
    g.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
    const dataUrl = canvas.toDataURL('image/jpeg', 0.92);
    if (dataUrl.length > MAX_LOGO_CHARS) {
      setStatus(`Logo too large after shrinking (${Math.round(dataUrl.length / 1024)} KB, max ${MAX_LOGO_CHARS / 1000} KB). Try a simpler image`, 'error');
      return;
    }
    template.branding.logo = dataUrl;
    renderLogo();
    setStatus(`Logo ready: ${canvas.width} × ${canvas.height} px`, 'ok');
  } catch (err) {
    setStatus(`Could not read that image: ${errorText(err)}`, 'error');
  }
}

function move(index: number, delta: number): void {
  const target = index + delta;
  const sheets = template.sheets;
  [sheets[index], sheets[target]] = [sheets[target], sheets[index]];
  renderSheets();
}

// ---------- tabs (6b) ----------

const TAB_IDS = ['report', 'branding', 'sheets', 'fields', 'proof'] as const;
type TabId = (typeof TAB_IDS)[number];

/** Tabs with the ARIA tab pattern: click, or ←/→/Home/End on the tab strip. */
function setupTabs(): void {
  const tabs = TAB_IDS.map((id) => document.getElementById(`tab-${id}`) as HTMLButtonElement);
  tabs.forEach((tab, i) => {
    tab.addEventListener('click', () => showTab(TAB_IDS[i]));
    tab.addEventListener('keydown', (e) => {
      const next = e.key === 'ArrowRight' ? i + 1 : e.key === 'ArrowLeft' ? i - 1 : e.key === 'Home' ? 0 : e.key === 'End' ? tabs.length - 1 : null;
      if (next === null) return;
      e.preventDefault();
      const j = (next + tabs.length) % tabs.length;
      showTab(TAB_IDS[j]);
      tabs[j].focus();
    });
  });
}

function showTab(id: TabId): void {
  for (const t of TAB_IDS) {
    const tab = document.getElementById(`tab-${t}`)!;
    const on = t === id;
    tab.setAttribute('aria-selected', String(on));
    tab.tabIndex = on ? 0 : -1;
    document.getElementById(`panel-${t}`)!.hidden = !on;
  }
  if (id === 'proof') renderProofNow();
  helpForTab(id); // an open Help panel follows the tab
  window.scrollTo({ top: 0 });
}

/** 6b: draw the Proof from the form as it is now (unsaved edits included). */
function renderProofNow(): void {
  renderProof(document.getElementById('proof-desk')!, document.getElementById('proof-pages')!, request, readForm(structuredClone(template)));
}

// ---------- report themes (6e) ----------

function renderThemes(): void {
  const host = document.getElementById('themes')!;
  host.replaceChildren(
    ...(Object.keys(THEMES) as ReportThemeId[]).map((id) => {
      const t = THEMES[id];
      const label = Object.assign(document.createElement('label'), { className: 'theme-option' });
      const radio = Object.assign(document.createElement('input'), { type: 'radio', name: 'theme', value: id, checked: (template.theme ?? 'classic') === id });
      radio.addEventListener('change', () => {
        if (radio.checked) template.theme = id;
      });
      // A tiny table drawn the way the theme draws it: header, then three rows.
      const swatch = Object.assign(document.createElement('span'), { className: `theme-swatch is-${id}` });
      swatch.setAttribute('aria-hidden', 'true');
      for (let r = 0; r < 4; r++) swatch.appendChild(document.createElement('i'));
      label.append(
        radio,
        swatch,
        Object.assign(document.createElement('b'), { textContent: t.name }),
        Object.assign(document.createElement('small'), { textContent: t.description }),
      );
      return label;
    }),
  );
}

// ---------- report presets (6f) ----------

/** One card per preset: a tiny table drawn with that preset's settings, its name and use. */
function renderPresets(): void {
  const host = document.getElementById('presets')!;
  host.replaceChildren(
    ...(Object.keys(REPORT_PRESETS) as ReportPresetId[]).map((id) => {
      const p = REPORT_PRESETS[id];
      const card = Object.assign(document.createElement('button'), { type: 'button', className: 'preset-option' });
      card.dataset.preset = id;
      card.setAttribute('aria-pressed', 'false');
      card.append(
        presetSample(p.settings),
        Object.assign(document.createElement('b'), { textContent: p.name }),
        Object.assign(document.createElement('small'), { textContent: p.useFor }),
        Object.assign(document.createElement('small'), { className: 'sets', textContent: p.sets }),
      );
      card.addEventListener('click', () => applyPreset(id));
      return card;
    }),
  );
  updatePresetState();
}

/** The same four rows in every card, written the way the preset writes them. */
function presetSample(s: PresetSettings): HTMLElement {
  const box = Object.assign(document.createElement('span'), { className: `preset-sample th-${s.theme}` });
  box.setAttribute('aria-hidden', 'true');
  const neg = s.negatives === 'brackets' ? '(320.00)' : '-320.00';
  const rows: Array<[string, string, string]> = [
    ['Cash', '12,450.00', ''],
    ['Fees', neg, s.negativeRed ? 'neg' : ''],
    ['Adjust.', s.zeroDash ? '–' : '0.00', ''],
  ];
  const table = document.createElement('table');
  const head = table.insertRow();
  head.append(Object.assign(document.createElement('th'), { textContent: 'Account' }), Object.assign(document.createElement('th'), { className: 'n', textContent: 'Amount' }));
  rows.forEach(([a, b, cls], i) => {
    const tr = table.insertRow();
    if (i % 2 === 1) tr.className = 'z';
    tr.insertCell().textContent = a;
    Object.assign(tr.insertCell(), { className: `n ${cls}`.trim(), textContent: b });
  });
  const total = table.insertRow();
  total.className = 'total';
  total.insertCell().textContent = 'Total';
  Object.assign(total.insertCell(), { className: s.accountingTotals ? 'n dbl' : 'n', textContent: '12,130.00' });
  box.appendChild(table);
  return box;
}

/** Fill the form with a preset's settings (on every tab it touches); nothing else changes. */
function applyPreset(id: ReportPresetId): void {
  const s = REPORT_PRESETS[id].settings;
  template.theme = s.theme;
  const radio = document.querySelector<HTMLInputElement>(`input[name="theme"][value="${s.theme}"]`);
  if (radio) radio.checked = true;
  (document.getElementById('negatives') as HTMLSelectElement).value = s.negatives;
  input('negative-red').checked = s.negativeRed;
  input('zero-dash').checked = s.zeroDash;
  input('accounting-totals').checked = s.accountingTotals;
  input('cover-page').checked = s.coverPage;
  input('contents').checked = s.contents;
  (document.getElementById('orientation') as HTMLSelectElement).value = s.orientation;
  updatePresetState();
  setStatus(`${REPORT_PRESETS[id].name} preset applied. Save to keep it`, 'ok');
}

/** Press the card whose settings the form matches now; otherwise say it's the author's own mix. */
function updatePresetState(): void {
  const current = matchPreset(presetSettingsOf(readForm(structuredClone(template))));
  document.querySelectorAll<HTMLButtonElement>('.preset-option').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.preset === current)));
  document.getElementById('preset-state')!.textContent = current
    ? `Matches the ${REPORT_PRESETS[current].name} preset. Change any setting and it becomes your own mix.`
    : 'Your own mix of settings. Pick a preset to start from one; the cover page, contents and orientation it sets are on the Report and pages tab.';
}

// ---------- save / close ----------

/** Copy the form's simple fields into a template: Save uses the real one, Proof a copy. */
function readForm(t: ReportTemplate): ReportTemplate {
  t.title = input('title').value.trim();
  t.subtitle = input('subtitle').value.trim();
  t.footerText = input('footer').value.trim();
  t.showUnfilteredFilters = input('show-all-filters').checked;
  t.pdf = {
    pageSize: (document.getElementById('page-size') as HTMLSelectElement).value as ReportTemplate['pdf']['pageSize'],
    orientation: (document.getElementById('orientation') as HTMLSelectElement).value as ReportTemplate['pdf']['orientation'],
  };
  t.branding.color = input('brand-color').value.toUpperCase();
  t.negatives = (document.getElementById('negatives') as HTMLSelectElement).value as NegativeStyle;
  t.negativeRed = input('negative-red').checked;
  t.zeroDash = input('zero-dash').checked;
  t.accountingTotals = input('accounting-totals').checked;
  t.coverPage = input('cover-page').checked;
  t.coverNote = (document.getElementById('cover-note') as HTMLTextAreaElement).value.trim();
  t.contents = input('contents').checked;
  t.contentsGroups = input('contents-groups').checked;
  t.watermark = input('watermark').value.trim();
  return t;
}

function save(): void {
  readForm(template);
  if (!template.sheets.some((s) => s.include)) {
    showTab('sheets');
    setStatus('Tick at least one sheet to save', 'error');
    return;
  }
  rememberSplitColors(template);
  close({ action: 'save', template });
}

/**
 * 5c-5: give every split value in the sample rows a colour, saved with the chart, so a value
 * keeps its colour whatever the filters (values seen later get unused colours). Skipped for
 * fields with very many values: beyond the 24 shown, the rest is "Other" anyway.
 */
function rememberSplitColors(t: ReportTemplate): void {
  for (const s of t.sheets) {
    const c = s.chart;
    if (!c?.splitBy || c.placement === 'none') continue;
    const data = request.chartSamples?.[s.name] ?? request.samples?.[s.name];
    const i = data ? findColumn(data.columns, c.splitBy) : -1;
    if (!data || i < 0) continue;
    const values = [...new Set(data.rows.map((r) => r[i]?.text || '(blank)'))];
    if (values.length > MAX_SPLIT_VALUES * 2) continue;
    c.colors = { ...c.colors, ...splitColors(values, c.colors) };
  }
}

function close(result: ConfigureResult): void {
  if (mockBridge) {
    if (result.action === 'save') mockBridge.close(JSON.stringify(result));
    else mockBridge.cancel();
    return;
  }
  if (!inTableau) {
    console.log('[PixelPrint preview] dialog result', result);
    setStatus(result.action === 'save' ? 'Preview: would save (see console)' : 'Preview: cancelled', 'ok');
    return;
  }
  tableau.extensions.ui.closeDialog(JSON.stringify(result)); // must be a non-empty string
}

// ---------- tiny DOM helpers ----------

function input(id: string): HTMLInputElement {
  return document.getElementById(id) as HTMLInputElement;
}

/** A header row; `help` puts a "?" (6g) on the named columns, opening that Help entry. */
function header(titles: string[], help: Record<string, string> = {}): HTMLTableRowElement {
  const tr = document.createElement('tr');
  for (const t of titles) {
    const th = Object.assign(document.createElement('th'), { textContent: t });
    if (help[t]) th.appendChild(helpButton(help[t], t));
    tr.appendChild(th);
  }
  return tr;
}

function cell(content: HTMLElement): HTMLTableCellElement {
  const td = document.createElement('td');
  td.appendChild(content);
  return td;
}

function checkbox(checked: boolean, onChange: (v: boolean) => void): HTMLInputElement {
  const box = Object.assign(document.createElement('input'), { type: 'checkbox', checked });
  box.addEventListener('change', () => onChange(box.checked));
  return box;
}

function text(value: string, placeholder: string, onChange: (v: string) => void): HTMLInputElement {
  const field = Object.assign(document.createElement('input'), { type: 'text', value, placeholder });
  field.addEventListener('input', () => onChange(field.value));
  return field;
}

/** Move one item so it ends up at index `to` (array order = report order). */
function moveItem<T>(list: T[], from: number, to: number): void {
  if (from === to) return;
  const [item] = list.splice(from, 1);
  list.splice(to, 0, item);
}

/**
 * A dotted grip (⠿) that reorders table rows by holding and dragging up or down.
 * Rows that take part carry data-drag-group=<group>; other rows (e.g. an open column editor)
 * are skipped. Pointer events rather than HTML5 drag-and-drop: same behaviour in Tableau's
 * embedded browser, and a clear drop line.
 */
function dragHandle(group: string, index: number, onDrop: (from: number, to: number) => void): HTMLTableCellElement {
  const td = Object.assign(document.createElement('td'), { className: 'drag-handle', textContent: '⠿', title: 'Drag to reorder' });
  td.addEventListener('pointerdown', (down) => {
    if (down.button !== 0) return;
    down.preventDefault();
    const row = td.closest('tr')!;
    const table = row.parentElement!;
    const rows = () => [...table.querySelectorAll<HTMLTableRowElement>(`:scope > tr[data-drag-group="${group}"]`)];
    let target = index;
    row.classList.add('dragging');
    td.setPointerCapture(down.pointerId);

    const mark = (e: PointerEvent) => {
      const all = rows();
      all.forEach((r) => r.classList.remove('drop-before', 'drop-after'));
      // Insertion point = first row whose middle is below the pointer.
      let slot = all.findIndex((r) => e.clientY < r.getBoundingClientRect().top + r.offsetHeight / 2);
      if (slot === -1) slot = all.length;
      if (slot < all.length) all[slot].classList.add('drop-before');
      else all[all.length - 1]?.classList.add('drop-after');
      target = slot > index ? slot - 1 : slot; // index after removing the dragged row
    };
    const end = (commit: boolean) => {
      td.removeEventListener('pointermove', mark);
      rows().forEach((r) => r.classList.remove('drop-before', 'drop-after', 'dragging'));
      if (commit && target !== index) onDrop(index, target);
    };
    td.addEventListener('pointermove', mark);
    td.addEventListener('pointerup', () => end(true), { once: true });
    td.addEventListener('pointercancel', () => end(false), { once: true });
  });
  return td;
}

function moveButton(label: string, disabled: boolean, onClick: () => void): HTMLButtonElement {
  const b = Object.assign(document.createElement('button'), { type: 'button', textContent: label, disabled, className: 'small' });
  b.addEventListener('click', onClick);
  return b;
}

void start();
