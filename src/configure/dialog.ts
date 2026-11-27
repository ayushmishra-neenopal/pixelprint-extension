import type {} from '@tableau/extensions-api-types'; // declares the global `tableau`
import '../style.css';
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
import type { ConfigureRequest, ConfigureResult, SavedRef } from './protocol';
import '../app/app.css';
import { adoptSession } from '../app/session';
import { getReport, saveReport, type SavedReportSummary, type Schedule } from '../app/store';
import { renderHome, renderJobs, renderSaved, type ScreenHooks } from '../app/screens';
import { renderSchedule } from '../app/schedule';
import { brandHtml } from '../app/login';
import { FORMATS, type ReportFormat } from '../ui/panelChrome';
import { icon } from '../ui/icons';
import { reconcile } from '../report/compat';
import { captureSheet } from '../tableau/viewImage';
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
  if (mockBridge) {
    request = JSON.parse(mockBridge.payload) as ConfigureRequest;
    setStatus('Mock dashboard (development)', 'warn');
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
  adoptSession(request.session); // the panel's login: calls to the local store carry it
  applyBrand(template.branding.color); // 6d: the report previews wear the report's colour
  render();
  renderThemes();
  renderPresets();
  setupApp();
  // 6g: Help panel for the open screen and "?" on busy sections (the wizard replaces "Start here")
  setupHelp({ firstUse: false, showTab: (t) => show(t === 'proof' ? 'preview' : t === 'sheets' ? 'build' : 'setup') });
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
  document.getElementById('cancel')!.addEventListener('click', () => close({ action: 'cancel', saved: savedRef }));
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

/** The sheets changed (included, order, a setting that reshapes an editor): redraw what shows them. */
function renderSheets(): void {
  renderVisualList();
  renderBuild();
  scheduleProof();
}

const typesOf = () => new Map(request.inventory.sheets.map((s) => [s.name, new Map(s.columns.map((c) => [c.name, c.dataType]))]));

// ---------- step 1: Select visuals ----------

type VisualFilter = 'all' | 'selected' | 'unselected';
let visualFilter: VisualFilter = 'all';
const thumbs = new Map<string, string>(); // sheet → data: URL of Tableau's image (helper), '' when there's none
let thumbQueue: Promise<void> = Promise.resolve();

/** What the sheet's Tableau visual is, from its design (mark type, shelves), for the list. */
function visualKind(name: string): { label: string; icon: Parameters<typeof icon>[0] } {
  const spec = request.specs?.[name];
  if (!spec) return { label: 'Worksheet', icon: 'table' };
  const marks = spec.marks.map((m) => m.type.toLowerCase());
  const shelves = [...spec.rows, ...spec.columns];
  const continuous = shelves.some((f) => f.continuous && f.role === 'measure');
  if (marks.some((m) => m === 'map' || m === 'polygon' || m === 'density') || shelves.some((f) => /latitude|longitude/i.test(f.name))) return { label: 'Map', icon: 'map' };
  if (marks.includes('pie')) return { label: 'Pie chart', icon: 'pie' };
  if (marks.includes('line')) return { label: 'Line chart', icon: 'scatter' };
  if (marks.includes('area')) return { label: 'Area chart', icon: 'scatter' };
  if (marks.includes('circle') || marks.includes('shape')) return { label: continuous ? 'Scatter / circles' : 'Circle view', icon: 'scatter' };
  if (marks.includes('square') && !continuous) return { label: shelves.length ? 'Highlight table' : 'Treemap', icon: 'grid' };
  if (marks.includes('text') || (!continuous && shelves.length)) return { label: 'Text table', icon: 'table' };
  if (marks.includes('bar') || continuous) return { label: 'Bar chart', icon: 'bars' };
  return { label: 'Worksheet', icon: 'table' };
}

/** How the sheet goes into PowerPoint, Word and Excel: an editable chart/table, or a picture. */
function officeKind(s: SheetSetting): 'editable' | 'image' {
  const c = s.chart;
  if (!c || c.placement === 'none' || c.source !== 'tableau') return 'editable';
  const types = typesOf().get(s.name) ?? new Map();
  const what = describeTableauVisual(request.specs?.[s.name], s.columns.map((col) => ({ name: col.name, id: col.id, dataType: types.get(col.name) ?? col.dataType ?? 'string' })), request.chartSamples?.[s.name] ?? request.samples?.[s.name]);
  return /^Editable/.test(what) ? 'editable' : 'image';
}

/** A newly ticked sheet without a chart: its own Tableau visual (editable when Office can, else Tableau's image). */
function tableauVisualChart(): ChartSetting {
  return { placement: 'only', source: 'tableau', type: 'column', series: [], grain: 'none', height: 'M', title: '', legend: true, labels: false };
}

function renderVisualList(): void {
  const table = document.getElementById('visual-list');
  if (!table) return;
  const query = (document.getElementById('visual-search') as HTMLInputElement).value.trim().toLowerCase();
  const n = template.sheets.length;
  const picked = template.sheets.filter((s) => s.include).length;
  // left: filter
  const nav = document.getElementById('visual-filter')!;
  const option = (id: VisualFilter, ic: Parameters<typeof icon>[0], label: string) => {
    const b = Object.assign(document.createElement('button'), { type: 'button', innerHTML: `${icon(ic)}<span>${label}</span>` });
    b.setAttribute('aria-pressed', String(visualFilter === id));
    b.addEventListener('click', () => {
      visualFilter = id;
      renderVisualList();
    });
    return b;
  };
  nav.replaceChildren(option('all', 'grid', `All worksheets (${n})`), option('selected', 'check', `Selected (${picked})`), option('unselected', 'layers', `Not selected (${n - picked})`));
  document.getElementById('visual-count')!.textContent = `${picked} selected`;

  table.replaceChildren(header(['', 'Preview', 'Name', 'Type', 'In PowerPoint, Word, Excel']));
  const shown = template.sheets.filter((s) => (visualFilter === 'all' || (visualFilter === 'selected') === s.include) && (!query || s.name.toLowerCase().includes(query) || s.title.toLowerCase().includes(query)));
  for (const s of shown) {
    const tr = document.createElement('tr');
    if (s.include) tr.className = 'selected';
    const box = checkbox(s.include, (v) => {
      s.include = v;
      if (v && !s.chart) s.chart = tableauVisualChart();
      renderSheets();
    });
    box.setAttribute('aria-label', `Include ${s.name}`);
    const thumb = Object.assign(document.createElement('div'), { className: 'thumb' });
    const kind = visualKind(s.name);
    const shot = thumbs.get(s.name);
    if (shot) thumb.innerHTML = `<img alt="" src="${shot}" />`;
    else {
      thumb.innerHTML = icon(kind.icon);
      if (shot === undefined) queueThumb(s.name);
    }
    const name = document.createElement('td');
    name.append(Object.assign(document.createElement('b'), { textContent: s.title.trim() || s.name }));
    if (s.title.trim() && s.title.trim() !== s.name) name.append(Object.assign(document.createElement('div'), { className: 'hint', textContent: s.name }));
    const type = Object.assign(document.createElement('span'), { className: 'badge', innerHTML: `${icon(kind.icon)}<span>${kind.label}</span>` });
    const office = officeKind(s);
    const chart = s.chart && s.chart.placement !== 'none';
    const out = Object.assign(document.createElement('span'), {
      className: `badge ${office}`,
      textContent: !s.include ? '—' : office === 'image' ? 'Tableau image' : chart && s.chart?.source === 'tableau' ? 'Editable (Tableau visual)' : chart ? 'Editable chart + table' : 'Editable table',
    });
    if (!s.include) out.className = 'badge muted';
    tr.append(cell(box), cell(thumb), name, cell(type), cell(out));
    tr.addEventListener('click', (e) => {
      if ((e.target as HTMLElement).closest('input,button,a')) return;
      box.click();
    });
    tr.style.cursor = 'pointer';
    table.appendChild(tr);
  }
  if (!shown.length) {
    const tr = document.createElement('tr');
    tr.appendChild(Object.assign(document.createElement('td'), { colSpan: 5, className: 'pp-empty', textContent: query ? 'No worksheet matches your search.' : 'Nothing here.' }));
    table.appendChild(tr);
  }
}

/** Tableau's own image of a sheet as its thumbnail, one at a time (PixelPrint's helper; skipped without it). */
function queueThumb(name: string): void {
  thumbs.set(name, '');
  thumbQueue = thumbQueue.then(async () => {
    const shot = await captureSheet(name).catch(() => undefined);
    if (!shot) return;
    thumbs.set(name, `data:image/png;base64,${shot.base64}`);
    renderVisualList();
  });
}

// ---------- step 3: Build report ----------

let selectedSheet = ''; // the visual open in the Edit Visual panel
type EditTab = 'format' | 'data' | 'export';
let editTab: EditTab = 'format';

function renderBuild(): void {
  const list = document.getElementById('build-order');
  if (!list) return;
  const included = template.sheets.filter((s) => s.include);
  if (!included.some((s) => s.name === selectedSheet)) selectedSheet = included[0]?.name ?? '';
  list.replaceChildren();
  included.forEach((s) => {
    const li = document.createElement('li');
    li.dataset.sheet = s.name;
    if (s.name === selectedSheet) li.className = 'active';
    const kind = visualKind(s.name);
    li.append(
      Object.assign(document.createElement('span'), { className: 'grip', textContent: '⠿', title: 'Drag to reorder' }),
      Object.assign(document.createElement('span'), { className: 'kind', innerHTML: icon(kind.icon) }),
      Object.assign(document.createElement('span'), { className: 'name', textContent: s.title.trim() || s.name, title: s.name }),
    );
    li.addEventListener('click', () => {
      selectedSheet = s.name;
      renderBuild();
      drawBuildProof();
    });
    orderDrag(li, list);
    list.appendChild(li);
  });
  if (!included.length) list.appendChild(Object.assign(document.createElement('li'), { className: 'hint', textContent: 'No visuals selected: go back to step 1.' }));
  renderEditPanel();
}

/** Drag a visual up or down the Build list; the report's order is template.sheets. */
function orderDrag(li: HTMLLIElement, list: HTMLElement): void {
  const grip = li.querySelector<HTMLElement>('.grip')!;
  grip.addEventListener('pointerdown', (down) => {
    if (down.button !== 0) return;
    down.preventDefault();
    const items = () => [...list.querySelectorAll<HTMLLIElement>('li[data-sheet]')];
    const from = items().indexOf(li);
    let to = from;
    li.classList.add('dragging');
    grip.setPointerCapture(down.pointerId);
    const mark = (e: PointerEvent) => {
      const all = items();
      all.forEach((x) => x.classList.remove('drop-before', 'drop-after'));
      let slot = all.findIndex((x) => e.clientY < x.getBoundingClientRect().top + x.offsetHeight / 2);
      if (slot === -1) slot = all.length;
      if (slot < all.length) all[slot].classList.add('drop-before');
      else all[all.length - 1]?.classList.add('drop-after');
      to = slot > from ? slot - 1 : slot;
    };
    const end = (commit: boolean) => {
      grip.removeEventListener('pointermove', mark);
      items().forEach((x) => x.classList.remove('drop-before', 'drop-after', 'dragging'));
      if (!commit || to === from) return;
      // move among the included sheets, keeping the others where they are
      const included = template.sheets.filter((s) => s.include);
      const moved = included[from];
      const target = included[to];
      const a = template.sheets.indexOf(moved);
      const b = template.sheets.indexOf(target);
      moveItem(template.sheets, a, b);
      renderSheets();
    };
    grip.addEventListener('pointermove', mark);
    grip.addEventListener('pointerup', () => end(true), { once: true });
    grip.addEventListener('pointercancel', () => end(false), { once: true });
  });
}

function renderEditPanel(): void {
  const panel = document.getElementById('edit-panel');
  if (!panel) return;
  const scroll = panel.querySelector('.edit-body')?.scrollTop ?? 0;
  const s = template.sheets.find((x) => x.name === selectedSheet);
  panel.replaceChildren();
  const head = Object.assign(document.createElement('div'), { className: 'edit-head' });
  head.appendChild(Object.assign(document.createElement('h2'), { textContent: 'Edit visual' }));
  if (!s) {
    head.appendChild(Object.assign(document.createElement('p'), { className: 'hint', textContent: 'Pick a visual on the left.' }));
    panel.appendChild(head);
    return;
  }
  const kind = visualKind(s.name);
  head.appendChild(Object.assign(document.createElement('div'), { className: 'edit-visual-name', innerHTML: `${icon(kind.icon)}<span></span>` }));
  head.querySelector('.edit-visual-name span')!.textContent = s.title.trim() || s.name;
  const tabs = Object.assign(document.createElement('div'), { className: 'edit-tabs' });
  tabs.setAttribute('role', 'tablist');
  for (const [id, label] of [['format', 'Format'], ['data', 'Data'], ['export', 'Export']] as Array<[EditTab, string]>) {
    const b = Object.assign(document.createElement('button'), { type: 'button', textContent: label });
    b.setAttribute('role', 'tab');
    b.setAttribute('aria-selected', String(editTab === id));
    b.addEventListener('click', () => {
      editTab = id;
      renderEditPanel();
    });
    tabs.appendChild(b);
  }
  head.appendChild(tabs);
  const body = Object.assign(document.createElement('div'), { className: 'edit-body' });
  const types = typesOf().get(s.name) ?? new Map<string, string>();
  if (editTab === 'format') {
    const title = text(s.title, s.name, (v) => {
      s.title = v;
      head.querySelector('.edit-visual-name span')!.textContent = v.trim() || s.name;
      const li = document.querySelector(`#build-order li[data-sheet="${CSS.escape(s.name)}"] .name`);
      if (li) li.textContent = v.trim() || s.name;
    });
    const field = Object.assign(document.createElement('label'), { className: 'pp-field' });
    field.append(Object.assign(document.createElement('span'), { textContent: 'Title in report' }), title);
    body.append(field, Object.assign(document.createElement('span'), { className: 'pp-label', textContent: 'Visual' }), chartEditor(s, types));
  } else if (editTab === 'data') {
    if (s.columns.length === 0) body.appendChild(Object.assign(document.createElement('p'), { className: 'hint', textContent: 'This sheet sends no columns.' }));
    else body.append(Object.assign(document.createElement('span'), { className: 'pp-label', textContent: 'Layout' }), layoutEditor(s), Object.assign(document.createElement('span'), { className: 'pp-label', textContent: 'Columns' }), columnsTable(s, types));
  } else {
    body.appendChild(exportExplain(s));
  }
  panel.append(head, body);
  body.scrollTop = scroll;
}

/** What each format gets for this visual. */
function exportExplain(s: SheetSetting): HTMLElement {
  const box = Object.assign(document.createElement('div'), { className: 'export-explain' });
  const c = s.chart && s.chart.placement !== 'none' ? s.chart : undefined;
  const office = officeKind(s);
  const table = !c || c.placement !== 'only';
  const visual = !c ? '' : c.source === 'tableau' ? (office === 'image' ? "Tableau's image of the sheet" : 'editable chart or table rebuilt from the sheet') : 'editable chart (PixelPrint)';
  const what = (fmt: string) => [visual, table ? 'editable table' : ''].filter(Boolean).join(' + ') || fmt;
  const rows: Array<[string, string, 'editable' | 'image']> = [
    ['PowerPoint', what(''), office],
    ['Word', what(''), office],
    ['Excel', `${what('')}${table ? ' (real numbers)' : ''}`, office],
    ['PDF', [c ? (c.source === 'tableau' ? "the sheet's visual" : 'chart') : '', table ? 'table' : ''].filter(Boolean).join(' + '), 'editable'],
  ];
  for (const [fmt, text, kind] of rows) {
    const row = Object.assign(document.createElement('div'), { className: 'row' });
    row.append(Object.assign(document.createElement('b'), { textContent: fmt }), Object.assign(document.createElement('span'), { textContent: text, style: 'flex:1' }));
    if (fmt !== 'PDF') row.append(Object.assign(document.createElement('span'), { className: `badge ${kind}`, textContent: kind === 'image' ? 'Image' : 'Editable' }));
    box.appendChild(row);
  }
  if (c?.source === 'tableau') {
    const types = typesOf().get(s.name) ?? new Map();
    box.appendChild(Object.assign(document.createElement('p'), { className: 'pp-help', textContent: describeTableauVisual(request.specs?.[s.name], s.columns.map((col) => ({ name: col.name, id: col.id, dataType: types.get(col.name) ?? col.dataType ?? 'string' })), request.chartSamples?.[s.name] ?? request.samples?.[s.name]) }));
  }
  return box;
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
  wrap.append(layoutEditor(s), chartEditor(s, types), columnsTable(s, types));
  return wrap;
}

/** The sheet's layout: Table (with grouping page breaks and a grand total) or Form (label/value blocks). */
function layoutEditor(s: SheetSetting): HTMLElement {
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
  return options;
}

/** Per-column settings: show, label, format, symbol, group, total, rules, order. */
function columnsTable(s: SheetSetting, types: Map<string, string>): HTMLElement {
  const form = s.layout === 'form';
  const wrap = Object.assign(document.createElement('div'), { className: 'table-scroll' });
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

// ---------- the PixelPrint window: screens and the wizard (UI redesign) ----------

const STEPS = ['visuals', 'setup', 'build', 'preview', 'schedule'] as const;
type Step = (typeof STEPS)[number];
type Screen = 'home' | 'saved' | 'jobs' | Step;
const STEP_NAMES: Record<Step, string> = { visuals: 'Select visuals', setup: 'Report setup', build: 'Build report', preview: 'Preview & export', schedule: 'Schedule' };
/** The Help panel's entries per screen (src/configure/help.ts, written for the old tabs). */
const HELP_FOR: Record<Screen, Parameters<typeof helpForTab>[0]> = { home: 'report', saved: 'report', jobs: 'report', visuals: 'sheets', setup: 'report', build: 'sheets', preview: 'proof', schedule: 'report' };

let screen: Screen = 'home';
let savedRef: SavedRef | undefined;
let formats: ReportFormat[] = ['pdf', 'pptx', 'xlsx'];
let editingSchedule: Schedule | undefined;
let scheduleFor: { name: string; id?: string; formats?: ReportFormat[] } | undefined;
/** Authors create, edit and schedule; viewers open saved reports and export them (as before the redesign). */
const authoring = () => request.authoring ?? true;
const FORMAT_ORDER: ReportFormat[] = ['pdf', 'pptx', 'xlsx', 'docx', 'csv'];

function setupApp(): void {
  document.getElementById('app-home')!.innerHTML = brandHtml();
  document.getElementById('app-home')!.addEventListener('click', (e) => {
    e.preventDefault();
    show('home');
  });
  const user = request.session?.user;
  const userBox = document.getElementById('app-user')!;
  if (user) {
    userBox.innerHTML = `<span class="avatar">${(user.name[0] ?? '?').toUpperCase()}</span><span></span>`;
    userBox.querySelector('span:last-child')!.textContent = user.name;
  }
  const closeBtn = document.getElementById('app-close') as HTMLButtonElement;
  closeBtn.innerHTML = icon('close');
  closeBtn.addEventListener('click', () => close({ action: 'cancel', saved: savedRef }));
  window.addEventListener('hashchange', () => {
    const h = location.hash.slice(1) as Screen;
    if (h && h !== screen && (['home', 'saved', 'jobs', ...STEPS] as string[]).includes(h)) show(h);
  });
  document.getElementById('search-icon')!.innerHTML = icon('search');
  document.getElementById('visual-search')!.addEventListener('input', () => renderVisualList());
  document.getElementById('select-all')!.addEventListener('click', () => {
    for (const s of template.sheets) {
      s.include = true;
      if (!s.chart) s.chart = tableauVisualChart();
    }
    renderSheets();
  });
  document.getElementById('select-none')!.addEventListener('click', () => {
    for (const s of template.sheets) s.include = false;
    renderSheets();
  });
  document.getElementById('back')!.addEventListener('click', () => step(-1));
  document.getElementById('next')!.addEventListener('click', () => step(1));
  document.getElementById('save-report')!.addEventListener('click', () => void saveToFolder());
  document.getElementById('save-report-2')!.addEventListener('click', () => void saveToFolder());
  document.getElementById('export-now')!.addEventListener('click', exportNow);
  setupOrientation();
  setupFormats();
  // any edit in the wizard redraws its preview (debounced)
  document.getElementById('form')!.addEventListener('input', scheduleProof);
  document.getElementById('form')!.addEventListener('change', scheduleProof);
  document.getElementById('setup-prev')!.addEventListener('click', () => pageStep(-1));
  document.getElementById('setup-next')!.addEventListener('click', () => pageStep(1));
  savedRef = request.saved;
  formats = template.formats?.length ? [...template.formats] : formats;
  syncFormats();
  renderStepper();
  const route = request.route ?? 'create';
  show(route === 'create' ? 'visuals' : route === 'schedule' ? 'schedule' : route);
}

function renderStepper(): void {
  const nav = document.getElementById('stepper')!;
  nav.replaceChildren();
  const at = STEPS.indexOf(screen as Step);
  STEPS.forEach((id, i) => {
    if (i > 0) nav.appendChild(Object.assign(document.createElement('span'), { className: `step-line${i <= at ? ' done' : ''}` }));
    const b = Object.assign(document.createElement('button'), { type: 'button', className: `step${i < at ? ' done' : ''}` });
    b.innerHTML = `<span class="num">${i < at ? icon('check') : i + 1}</span><span></span>`;
    b.querySelector('span:last-child')!.textContent = STEP_NAMES[id];
    if (i === at) b.setAttribute('aria-current', 'step');
    b.addEventListener('click', () => show(id));
    nav.appendChild(b);
  });
}

/** Open a screen (Home, Saved reports, Scheduled jobs) or a wizard step. */
function show(next: Screen): void {
  if (!authoring() && next !== 'home' && next !== 'saved') next = 'home';
  if ((STEPS as readonly string[]).includes(next) && next !== 'visuals' && next !== 'schedule' && !template.sheets.some((s) => s.include)) {
    setStatus('Select at least one visual first', 'warn');
    next = 'visuals';
  }
  screen = next;
  if (location.hash.slice(1) !== next) history.replaceState(null, '', `#${next}`);
  for (const id of ['home', 'saved', 'jobs']) document.getElementById(`screen-${id}`)!.hidden = id !== next;
  for (const id of STEPS) document.getElementById(`step-${id}`)!.hidden = id !== next;
  const inWizard = (STEPS as readonly string[]).includes(next);
  document.getElementById('stepper')!.hidden = !inWizard;
  const actions = document.getElementById('app-actions')!;
  actions.hidden = !inWizard || next === 'schedule';
  document.getElementById('app-crumb')!.textContent = next === 'home' ? 'Home' : next === 'saved' ? 'Saved reports' : next === 'jobs' ? 'Scheduled jobs' : savedRef ? `${savedRef.name} · ${STEP_NAMES[next as Step]}` : `Create report · ${STEP_NAMES[next as Step]}`;
  if (inWizard) {
    renderStepper();
    const i = STEPS.indexOf(next as Step);
    const back = document.getElementById('back') as HTMLButtonElement;
    back.innerHTML = `${icon('arrowLeft')}<span>${i === 0 ? 'Home' : 'Back'}</span>`;
    const fwd = document.getElementById('next') as HTMLButtonElement;
    fwd.innerHTML = `<span>${next === 'preview' ? 'Schedule' : 'Next'}</span>${icon('arrowRight')}`;
    document.getElementById('save-report')!.innerHTML = `${icon('layers')}<span>${savedRef ? 'Save report' : 'Save report…'}</span>`;
  }
  (document.getElementById('app-main') as HTMLElement).scrollTop = 0;
  helpForTab(HELP_FOR[next]);
  const hooks = screenHooks();
  if (next === 'home') void renderHome(document.getElementById('screen-home')!, hooks);
  else if (next === 'saved') void renderSaved(document.getElementById('screen-saved')!, hooks);
  else if (next === 'jobs') void renderJobs(document.getElementById('screen-jobs')!, hooks);
  else if (next === 'visuals') renderVisualList();
  else if (next === 'build') renderBuild();
  else if (next === 'schedule') openSchedule();
  drawProofs();
}

function step(delta: number): void {
  const i = STEPS.indexOf(screen as Step);
  if (i < 0) return;
  if (delta < 0 && i === 0) return show('home');
  if (delta > 0 && screen === 'visuals' && !template.sheets.some((s) => s.include)) {
    setStatus('Select at least one visual to continue', 'error');
    return;
  }
  show(STEPS[Math.min(STEPS.length - 1, Math.max(0, i + delta))]);
}

function screenHooks(): ScreenHooks {
  return {
    authoring: authoring(),
    user: request.session?.user,
    dashboard: request.inventory.dashboard,
    currentId: savedRef?.id,
    onCreate: () => {
      if (savedRef) startNewReport();
      show('visuals');
    },
    onOpen: (id) => void openSaved(id),
    onExport: (id, f) => void exportSaved(id, f),
    onSchedule: (r?: SavedReportSummary) => {
      editingSchedule = undefined;
      scheduleFor = r ? { name: r.name, id: r.id, formats: r.formats } : undefined;
      show('schedule');
    },
    onEditSchedule: (s) => {
      editingSchedule = s;
      scheduleFor = { name: s.name, id: s.reportId, formats: s.formats };
      show('schedule');
    },
  };
}

/** "Create report" from a saved report: start from the dashboard's current settings again, unlinked. */
function startNewReport(): void {
  savedRef = undefined;
  template = structuredClone(request.template);
  reloadForm();
}

/** Fill every field from `template` again (a saved report was opened, or a new report started). */
function reloadForm(): void {
  render();
  renderThemes();
  renderPresets();
  formats = template.formats?.length ? [...template.formats] : ['pdf', 'pptx', 'xlsx'];
  syncFormats();
  syncOrientation();
  applyBrand(template.branding.color);
}

async function openSaved(id: string): Promise<void> {
  setStatus('Opening the saved report…', 'busy');
  try {
    const saved = await getReport(id);
    const { template: t, report } = reconcile(saved.template, request.inventory);
    template = t;
    fixReport = report;
    fixes.clear();
    savedRef = { id: saved.id, name: saved.name };
    reloadForm();
    setStatus(`Opened "${saved.name}"`, 'ok');
    show('visuals');
  } catch (err) {
    setStatus(`Couldn't open it: ${errorText(err)}`, 'error');
  }
}

/** Export a saved report: its settings go to the panel, which exports them with every row. */
async function exportSaved(id: string, f: ReportFormat[]): Promise<void> {
  setStatus('Opening the saved report…', 'busy');
  try {
    const saved = await getReport(id);
    const { template: t } = reconcile(saved.template, request.inventory);
    if (!t.sheets.some((s) => s.include)) {
      setStatus('None of its visuals are on this dashboard', 'error');
      return;
    }
    rememberSplitColors(t);
    close({ action: 'save', template: t, saved: { id: saved.id, name: saved.name }, export: f });
  } catch (err) {
    setStatus(`Couldn't export it: ${errorText(err)}`, 'error');
  }
}

/** Keep the report (its settings) in the project folder, under a name. */
async function saveToFolder(): Promise<boolean> {
  const t = readForm(structuredClone(template));
  if (!t.sheets.some((s) => s.include)) {
    show('visuals');
    setStatus('Select at least one visual first', 'error');
    return false;
  }
  let name = savedRef?.name ?? (t.title || request.inventory.dashboard);
  if (!savedRef) {
    const answer = window.prompt('Save the report as:', name);
    if (answer === null) return false;
    name = answer.trim() || name;
  }
  rememberSplitColors(t);
  setStatus('Saving the report…', 'busy');
  try {
    const { id } = await saveReport({ id: savedRef?.id, name, dashboard: request.inventory.dashboard, formats, template: t });
    savedRef = { id, name };
    show(screen);
    syncFormats(); // the buttons now name the saved report
    setStatus(`Saved "${name}" in the project folder`, 'ok');
    return true;
  } catch (err) {
    setStatus(`Not saved: ${errorText(err)}`, 'error');
    return false;
  }
}

/** Step 4's Export: save the settings, close, and let the panel export every chosen format (all rows). */
function exportNow(): void {
  readForm(template);
  if (!template.sheets.some((s) => s.include)) return show('visuals');
  if (!formats.length) {
    setStatus('Pick at least one format', 'error');
    return;
  }
  rememberSplitColors(template);
  close({ action: 'save', template, saved: savedRef, export: formats.filter((f) => FORMAT_ORDER.includes(f)) });
}

function openSchedule(): void {
  const host = document.getElementById('step-schedule')!;
  const name = scheduleFor?.name ?? savedRef?.name ?? (input('title').value.trim() || request.inventory.dashboard);
  renderSchedule(host, {
    name,
    dashboard: request.inventory.dashboard,
    formats: scheduleFor?.formats ?? formats,
    reportId: scheduleFor?.id ?? savedRef?.id,
    existing: editingSchedule,
    onSaved: (s) => {
      editingSchedule = s;
      setStatus(s.status === 'active' ? 'Schedule activated (saved; delivery isn’t connected yet)' : 'Schedule saved', 'ok');
    },
    onBack: () => (scheduleFor && !savedRef ? show('jobs') : show('preview')),
  });
}

// ---- report setup: orientation buttons, output formats, page preview ----

function setupOrientation(): void {
  const host = document.getElementById('orientation-pick')!;
  const sel = document.getElementById('orientation') as HTMLSelectElement;
  for (const [v, label, ic] of [['portrait', 'Portrait', 'page'], ['landscape', 'Landscape', 'slides'], ['auto', 'Auto', 'refresh']] as const) {
    const b = Object.assign(document.createElement('button'), { type: 'button', innerHTML: `${icon(ic)}<span>${label}</span>` });
    b.dataset.value = v;
    b.title = v === 'auto' ? 'Landscape when a sheet has more than 6 columns' : '';
    b.addEventListener('click', () => {
      sel.value = v;
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      syncOrientation();
    });
    host.appendChild(b);
  }
  sel.addEventListener('change', syncOrientation);
  syncOrientation();
}

function syncOrientation(): void {
  const value = (document.getElementById('orientation') as HTMLSelectElement).value;
  document.querySelectorAll<HTMLButtonElement>('#orientation-pick button').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.value === value)));
}

function setupFormats(): void {
  for (const hostId of ['format-picks', 'export-picks']) {
    const host = document.getElementById(hostId)!;
    for (const f of FORMAT_ORDER) {
      const label = Object.assign(document.createElement('label'), { className: 'format-pick' });
      const box = Object.assign(document.createElement('input'), { type: 'checkbox' });
      box.dataset.format = f;
      box.addEventListener('change', () => {
        formats = FORMAT_ORDER.filter((x) => (x === f ? box.checked : formats.includes(x)));
        syncFormats();
      });
      label.append(box);
      label.insertAdjacentHTML('beforeend', `${icon(FORMATS[f].icon)}<span>${FORMATS[f].name}</span>`);
      host.appendChild(label);
    }
  }
}

function syncFormats(): void {
  document.querySelectorAll<HTMLInputElement>('input[data-format]').forEach((b) => (b.checked = formats.includes(b.dataset.format as ReportFormat)));
  const n = formats.length;
  document.getElementById('export-title')!.textContent = n ? `Export ${n} format${n === 1 ? '' : 's'}` : 'Export';
  const btn = document.getElementById('export-now') as HTMLButtonElement;
  btn.innerHTML = `${icon('download')}<span>${n ? `Export ${formats.map((f) => FORMATS[f].label).join(', ')}` : 'Pick a format'}</span>`;
  btn.disabled = !n;
  document.getElementById('export-note')!.textContent = 'Exports read every row of every sheet, then download. Charts and tables are editable in PowerPoint, Word and Excel where Office supports them; other visuals go in as Tableau images.';
  document.getElementById('save-report-2')!.innerHTML = `${icon('layers')}<span>${savedRef ? `Save "${savedRef.name}"` : 'Save report…'}</span>`;
  document.getElementById('saved-where')!.textContent = savedRef ? 'Saved reports keep their settings and every file exported from them in the project folder (saved-reports).' : 'Save the report to reopen it later; its exports are then kept with it.';
}

let proofTimer = 0;
/** Redraw the open step's page preview soon (typing doesn't redraw on every key). */
function scheduleProof(): void {
  window.clearTimeout(proofTimer);
  proofTimer = window.setTimeout(drawProofs, 350);
}

function drawProofs(): void {
  if (!template) return;
  const tpl = () => readForm(structuredClone(template));
  if (screen === 'setup') renderProof(document.getElementById('setup-desk')!, document.getElementById('setup-pages')!, request, tpl(), { onSelect: updatePageLabel });
  if (screen === 'build') drawBuildProof();
  if (screen === 'preview') renderProof(document.getElementById('proof-desk')!, document.getElementById('proof-pages')!, request, tpl());
  if (screen === 'setup') updatePageLabel();
}

function drawBuildProof(): void {
  renderProof(document.getElementById('build-desk')!, document.getElementById('build-pages')!, request, readForm(structuredClone(template)), {
    select: selectedSheet ? `sheet:${selectedSheet}` : undefined,
    onSelect: (key) => {
      if (!key.startsWith('sheet:')) return;
      selectedSheet = key.slice(6);
      renderBuild();
    },
  });
}

/** Report setup's ‹ › page buttons step through the preview's pages. */
function pageStep(delta: number): void {
  const buttons = [...document.querySelectorAll<HTMLButtonElement>('#setup-pages button')];
  const i = buttons.findIndex((b) => b.getAttribute('aria-pressed') === 'true');
  buttons[Math.min(buttons.length - 1, Math.max(0, i + delta))]?.click();
  updatePageLabel();
}

function updatePageLabel(): void {
  const buttons = [...document.querySelectorAll<HTMLButtonElement>('#setup-pages button')];
  const i = buttons.findIndex((b) => b.getAttribute('aria-pressed') === 'true');
  document.getElementById('setup-page-label')!.textContent = buttons.length ? `Page ${i + 1} of ${buttons.length}: ${buttons[i]?.firstChild?.textContent ?? ''}` : '';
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
  t.formats = [...formats];
  return t;
}

/** Save & close: the settings go into the workbook (the panel exports with them). */
function save(): void {
  readForm(template);
  if (!template.sheets.some((s) => s.include)) {
    show('visuals');
    setStatus('Select at least one visual to save', 'error');
    return;
  }
  rememberSplitColors(template);
  close({ action: 'save', template, saved: savedRef });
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
    if (result.action === 'save' || result.saved) mockBridge.close(JSON.stringify(result));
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
