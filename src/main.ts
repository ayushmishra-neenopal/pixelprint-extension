import type { Dashboard, Worksheet } from '@tableau/extensions-api-types';
import './style.css';
import './app/theme.css';
import { addBrandMark } from './app/brandMark';
import { fitWindowToScreen } from './app/fitWindow';
import { downloadViaBlobLink, timestamp } from './download';
import { buildCsvExport, safeFileName } from './export/csv';
import type { PdfOptions } from './export/pdf';
import { buildPdfOffThread } from './export/pdfRunner';
import { errorText, log, setStatus } from './log';
import { cleanColumnName, inferColumnFormat } from './report/columns';
import type { ConfigureRequest, ConfigureResult } from './configure/protocol';
import type { ReportContext } from './report/context';
import { checkBeforeRender, checkPdf } from './report/quality';
import {
  DEFAULT_BRAND_COLOR,
  fieldLabel,
  parseTemplate,
  sheetTitle,
  applyColumns,
  type SheetSetting,
  TEMPLATE_SETTINGS_KEY,
  templateFilters,
  templateParameters,
  type Inventory,
  type ReportTemplate,
} from './report/template';
import { blocksExport, describeIssues, reconcile, type CompatReport } from './report/compat';
import { cellStyle, rowStyle } from './report/conditional';
import { readFilters, type AppliedFilter } from './tableau/filters';
import { readParameters, type ParameterValue } from './tableau/parameters';
import { readSheetAll, readSheetColumns, readSheetPreview, type SheetData } from './tableau/sheets';
import { buildSheetChart, chartOptionsFor, wantsChart, type SheetChart } from './charts/model';
import { readSheetSpec, type SheetSpec } from './charts/suggest';
import { buildTableauVisual, fromTableauVisual } from './charts/tableauVisual';
import { workbookName } from './tableau/viewImage';
import { pageLayout, sheetChartRoom } from './report/page';
import { applyBrand } from './ui/brand';
import { friendlyError, startProgress, toast } from './ui/feedback';
import { icon, iconEl } from './ui/icons';
import { FORMATS, setupExportMenu, setupSizeModes, type ReportFormat } from './ui/panelChrome';
import { setupGuide } from './ui/guide';
import { addRecentFile, reopenEntry, showEntry, signOutInZone, type FrameControl, type WindowScreen } from './app/entry';

const PREVIEW_ROWS = 200; // enough to see 5b colours on chart sheets whose first rows are another mark layer; the box scrolls
const CHART_PREVIEW_ROWS = 5000; // 5c: rows read for a sheet's chart preview (exports read every row)
const PROOF_SAMPLE_ROWS = 40; // rows per sheet handed to the Configure dialog's Proof (6b)
const PROOF_CHART_ROWS = 2000; // 5c: rows per chartable sheet for the Proof's chart
const PROOF_CHART_CELLS = 60_000; // 5c: all chart samples together (≈ 2.5 MB of JSON at most)
const REFRESH_DEBOUNCE_MS = 400;

let dashboard: Dashboard | undefined;
let refreshTimer: number | undefined;
let refreshRun = 0; // newest refresh wins; older ones stop rendering
const includeInReport = new Map<string, boolean>(); // sheet name → ticked; session override of the template
const openPreviews = new Set<string>(); // sheets whose preview is open (full size mode)
let previewsInitialised = false;
let template: ReportTemplate | undefined; // saved report template (Configure…), reconciled with the dashboard
let busy = false;
let exportMenu: ReturnType<typeof setupExportMenu> | undefined;
let lastCompat: CompatReport | undefined;

const isAuthoring = () => tableau.extensions.environment?.mode === 'authoring';

/** This page is the big PixelPrint window (index.html?window), not the dashboard area. */
const IN_WINDOW = new URLSearchParams(location.search).has('window');
/** The name given at "Create report": the report's name in the panel and its exported files' names. */
let reportName: string | undefined;

/** "Create report" suggests the Tableau workbook's name + "_pixel_perfect" (the dashboard's, without the helper). */
async function suggestReportName(fallback: string): Promise<{ name: string; from: 'workbook' | 'dashboard' }> {
  const workbook = await workbookName();
  const base = (workbook ?? fallback)
    .replace(/\.(twbx?)$/i, '')
    .replace(/[\\/:*?"<>|]+/g, ' ')
    .trim()
    .replace(/\s+/g, '_');
  return { name: `${base || 'Report'}_pixel_perfect`, from: workbook ? 'workbook' : 'dashboard' };
}
/**
 * The PixelPrint window's size, from the user's own screen (Tableau's window can't be resized by
 * hand, so it opens at a size that fits): about 85% of the screen, so Tableau stays visible around
 * it; never cramped (1024 × 680, where the report panel and Home still lay out comfortably) and
 * never oversized (1440 × 920: wider only stretches the lines). A screen smaller than that gets
 * nearly all of it.
 */
function windowSize(): { width: number; height: number } {
  // Tableau's own browser may report the screen in real pixels while Tableau scales the window by
  // the Windows display scaling (125% on most laptops): so the screen is counted at 125% or more
  const scale = Math.max(window.devicePixelRatio || 1, 1.25);
  const availW = (screen.availWidth || 1366) / scale;
  const availH = (screen.availHeight || 728) / scale;
  const width = Math.round(Math.min(availW - 40, Math.max(960, Math.min(1440, availW * 0.88))));
  // Tableau adds its title bar (about 32 px) on top of this height
  const height = Math.round(Math.min(availH - 60, Math.max(560, Math.min(880, availH * 0.9 - 40))));
  return { width, height };
}
let windowOpen = false;

/**
 * The dashboard area opens the big PixelPrint window: the same page, as a Tableau popup.
 * Tableau's "window" style (Tableau 2022.4+): a window of its own that the user can resize
 * (and move), and the dashboard's filters stay usable while it's open (exports read them).
 * The extension can only suggest its first size; the user adjusts it from there.
 */
async function openWindow(screen: WindowScreen = 'home'): Promise<void> {
  const email = signedInEmail();
  if (IN_WINDOW || !email) return;
  if (windowOpen) {
    toast('info', 'PixelPrint is already open', 'Its window is open: switch to it, or close it to open another screen.');
    return;
  }
  windowOpen = true;
  try {
    const url = new URL(location.href);
    url.searchParams.set('window', '1');
    const size = windowSize();
    url.searchParams.set('asked', `${size.width}x${size.height}`);
    const reply = await tableau.extensions.ui.displayDialogAsync(url.href, JSON.stringify({ email, screen }), { ...size, dialogStyle: tableau.DialogStyle.Window });
    const result = JSON.parse(reply || '{}') as { action?: string };
    if (result.action === 'signout') signOutInZone();
  } catch (err) {
    log(`PixelPrint window closed (${errorText(err)})`); // closed with Tableau's own button
  } finally {
    windowOpen = false;
  }
}

/** Who signed in (the entry screens keep it for this session). */
function signedInEmail(): string {
  try {
    return sessionStorage.getItem('pixelprint.signedIn') ?? '';
  } catch {
    return '';
  }
}

/**
 * A page shown on top of this one, for the PixelPrint window (Tableau shows one popup at a time):
 * Configure opens here. It talks to us as it would to Tableau's dialog, through the bridge
 * dialog.ts looks for on its parent.
 */
function showInPage(url: string, payload: string, width: number, height: number): Promise<string> {
  return new Promise<string>((resolve, reject) => {
    const overlay = Object.assign(document.createElement('div'), { className: 'pp-inpage' });
    const frame = Object.assign(document.createElement('iframe'), { src: url, title: 'Configure report' });
    frame.style.cssText = `width:min(${width}px,96vw);height:min(${height}px,94vh)`;
    const done = () => {
      overlay.remove();
      delete (window as unknown as Record<string, unknown>).__pixelprintMockDialog;
    };
    (window as unknown as Record<string, unknown>).__pixelprintMockDialog = {
      payload,
      close: (result: string) => {
        done();
        resolve(result);
      },
      cancel: () => {
        done();
        reject(new Error('Closed'));
      },
    };
    overlay.appendChild(frame);
    document.body.appendChild(overlay);
  });
}

async function start(): Promise<void> {
  // Development only: ?mock replaces Tableau with a fake dashboard (src/dev/mockTableau.ts).
  // `npm run build` has DEV false and MODE 'production', so the mock never ships; the
  // `npm run build:mocktest` check build (MODE 'mocktest') keeps it to test the real bundle + CSP.
  if ((import.meta.env.DEV || import.meta.env.MODE === 'mocktest') && new URLSearchParams(location.search).has('mock'))
    (await import('./dev/mockTableau')).installMock();

  addBrandMark(document.getElementById('brand')!);
  document.getElementById('configure')!.innerHTML = icon('settings');
  document.getElementById('refresh')!.innerHTML = icon('refresh');
  // the filters fold to one line in a short zone; the log says which layout and why (a viewer's
  // zone can come out much smaller than the author's, e.g. Automatic dashboard size)
  setupSizeModes((size, w, h) => {
    (document.getElementById('filters-block') as HTMLDetailsElement).open = size !== 'compact';
    const what =
      { tiny: 'Export button only (the area is under 160 px tall or 300 px wide)', compact: 'compact layout, filters folded (the area is under 380 px tall)', full: 'full layout' }[size] ?? size;
    log(`Panel area ${w} × ${h} px: ${what}`);
  });
  // 6g: the guide works from the start, even before (or without) a connection to Tableau
  setupGuide(() => {
    try {
      return isAuthoring();
    } catch {
      return false;
    }
  });

  if (typeof tableau === 'undefined' || !tableau.extensions) {
    setStatus('Tableau library missing', 'error');
    showPanelMessage("PixelPrint can't start", 'The Tableau Extensions library did not load. Reload the extension (▾ → Reload).');
    log('window.tableau is missing: is /lib/tableau.extensions.1.latest.min.js reachable?', 'error');
    return;
  }

  let windowPayload = '';
  try {
    if (IN_WINDOW) {
      // the big PixelPrint window, opened from the dashboard area after sign-in: Tableau gives it
      // the dashboard too (sheets, filters, settings), so the whole panel runs here
      windowPayload = await tableau.extensions.initializeDialogAsync();
    } else {
      // 'configure' is wired to the "Configure…" menu item declared in the .trex <context-menu>:
      // it opens the PixelPrint window (when signed in), where Configure is
      await tableau.extensions.initializeAsync({
        configure: () => {
          void openWindow('create');
          return {};
        },
      });
    }
  } catch (err) {
    // Expected when the page is opened directly in a browser instead of inside a dashboard.
    setStatus('Not running inside Tableau', 'warn');
    showPanelMessage(
      'Open this inside a Tableau dashboard',
      import.meta.env.DEV
        ? 'PixelPrint is a dashboard extension. On the dev server you can preview it with ?mock at the end of the address.'
        : 'PixelPrint is a dashboard extension: add it to a dashboard in Tableau to use it.',
    );
    log(`initializeAsync failed: ${errorText(err)}`, 'warn');
    return;
  }

  dashboard = tableau.extensions.dashboardContent?.dashboard;
  if (!dashboard) {
    setStatus('No dashboard found', 'error');
    showPanelMessage('No dashboard found', 'Add PixelPrint to a dashboard (not a worksheet), then reload it.');
    return;
  }

  // the dashboard area: the landing page and sign-in (UI only for now), then a card that opens
  // the big PixelPrint window. The window: Home, then the export panel (all of PixelPrint).
  if (IN_WINDOW) {
    let email = '';
    let screen: WindowScreen = 'home';
    try {
      const sent = JSON.parse(windowPayload || '{}') as { email?: string; screen?: WindowScreen };
      email = sent.email ?? '';
      screen = sent.screen ?? 'home';
    } catch {
      email = '';
    }
    document.body.classList.add('in-window');
    fitWindowToScreen();
    showEntry({
      mode: 'window',
      dashboard: dashboard.name,
      email,
      screen,
      onOpenPanel: (name) => {
        reportName = name;
        log(name ? `Creating report "${name}"` : 'Export panel opened from Home');
        updateReportLine();
      },
      suggestReportName: () => suggestReportName(dashboard?.name ?? ''),
      onSignOut: () => tableau.extensions.ui.closeDialog(JSON.stringify({ action: 'signout' })),
    });
  } else {
    // the toolbar: each action opens the window at its screen; recent files below
    showEntry({ mode: 'zone', dashboard: dashboard.name, onOpenPanel: () => undefined, onOpenWindow: (s) => void openWindow(s), frame: dashboardFrame(dashboard) });
  }
  const homeButton = document.getElementById('home') as HTMLButtonElement;
  homeButton.innerHTML = '<svg class="icon" viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3.5 11 12 4l8.5 7"/><path d="M5.5 9.5V20h13V9.5"/></svg>';
  homeButton.hidden = false;
  homeButton.addEventListener('click', reopenEntry);

  renderEnvironment();
  exportMenu = setupExportMenu((f) => void exportReport(f));
  const refreshButton = document.getElementById('refresh') as HTMLButtonElement;
  refreshButton.disabled = false;
  refreshButton.addEventListener('click', () => void refresh('manual refresh'));

  // Authors get Configure and the developer tools; viewers just export (6a).
  const details = document.getElementById('details') as HTMLDetailsElement;
  details.hidden = false;
  if (isAuthoring()) {
    const configureButton = document.getElementById('configure') as HTMLButtonElement;
    configureButton.hidden = false;
    configureButton.addEventListener('click', () => void openConfigure());
  } else {
    document.getElementById('chart-lab-block')!.hidden = true;
  }

  // Phase 5c probe (authors only): loaded only when used
  const chartLab = document.getElementById('chart-lab-run') as HTMLButtonElement;
  chartLab.disabled = false;
  chartLab.addEventListener('click', async () => {
    chartLab.disabled = true;
    try {
      const { runChartProbe } = await import('./charts/probe');
      await runChartProbe(document.getElementById('chart-lab-out')!);
    } catch (err) {
      log(`Chart lab failed: ${errorText(err)}`, 'error');
    } finally {
      chartLab.disabled = false;
    }
  });
  // 5c-1 diagnostics (authors only): getVisualSpecificationAsync for every sheet, as JSON
  const specs = document.getElementById('specs-download') as HTMLButtonElement;
  specs.disabled = false;
  specs.addEventListener('click', async () => {
    if (!dashboard) return;
    specs.disabled = true;
    try {
      const { readSheetSpecs } = await import('./charts/specs');
      const env = tableau.extensions.environment;
      const file = await readSheetSpecs(dashboard, { tableauVersion: env.tableauVersion, apiVersion: env.apiVersion, context: env.context });
      downloadViaBlobLink(new Blob([file.json], { type: 'application/json' }), `${safeFileName(dashboard.name)} sheet specs ${timestamp()}.json`, 'application/json');
      log(`Sheet specs: ${file.sheets} sheets, ${file.failed} without a visual specification, ${Math.round(file.json.length / 1024)} KB`, file.failed ? 'warn' : 'ok');
      toast('ok', 'Sheet specs downloaded', `${file.sheets} sheet${file.sheets === 1 ? '' : 's'}. Look in your downloads.`);
    } catch (err) {
      log(`Sheet specs failed: ${errorText(err)}`, 'error');
      toast('error', "Sheet specs weren't saved", errorText(err));
    } finally {
      specs.disabled = false;
    }
  });
  for (const id of ['page-size', 'orientation']) document.getElementById(id)!.addEventListener('change', updateReportLine);

  await loadTemplate();
  await listenForChanges(dashboard);
  await refresh('first load');
  exportMenu.setEnabled(true);
}

// ---------- live refresh ----------

async function listenForChanges(db: Dashboard): Promise<void> {
  // Filters live on worksheets; one dashboard filter fires once per sheet it applies to,
  // hence the debounce.
  for (const sheet of db.worksheets) {
    sheet.addEventListener(tableau.TableauEventType.FilterChanged, () => scheduleRefresh(`filter changed on "${sheet.name}"`));
  }
  try {
    const { raw } = await readParameters(db);
    for (const p of raw) {
      p.addEventListener(tableau.TableauEventType.ParameterChanged, () => scheduleRefresh(`parameter "${p.name}" changed`));
    }
  } catch (err) {
    log(`Could not listen to parameters: ${errorText(err)}`, 'warn');
  }
}

function scheduleRefresh(reason: string): void {
  window.clearTimeout(refreshTimer);
  refreshTimer = window.setTimeout(() => void refresh(reason), REFRESH_DEBOUNCE_MS);
}

async function refresh(reason: string): Promise<void> {
  if (!dashboard) return;
  const run = ++refreshRun;
  const started = performance.now();
  if (!busy) setStatus('Reading the dashboard…', 'busy');

  try {
    const [filters, params] = await Promise.all([readFilters(dashboard), readParameters(dashboard)]);
    const previews: Array<SheetData | Error> = [];
    const sheets = orderedWorksheets();
    for (const sheet of sheets) {
      const setting = sheetSetting(sheet.name);
      const chart = wantsChart(setting);
      previews.push(
        // 5c: a chart needs more than the table preview's first rows to be right
        await readSheetPreview(sheet, chart ? CHART_PREVIEW_ROWS : PREVIEW_ROWS)
          .then(async (raw) => {
            const d = applyColumns(firstRows(raw, PREVIEW_ROWS), setting);
            if (chart) d.chart = await sheetChart(sheet, raw, setting);
            return d;
          })
          .catch((err: unknown) => new Error(errorText(err))),
      );
    }
    if (run !== refreshRun) return; // a newer refresh started meanwhile

    renderFilters(filters);
    renderParameters(params.values);
    renderSheets(sheets, previews);

    const ms = Math.round(performance.now() - started);
    document.getElementById('updated')!.textContent = `Updated ${new Date().toLocaleTimeString()}`;
    if (!busy) setStatus('Ready', 'ok');
    log(`Refreshed after ${reason}: ${filters.length} filters, ${params.values.length} parameters, ${ms} ms`, 'ok');
  } catch (err) {
    if (run !== refreshRun) return;
    setStatus("Couldn't read the dashboard", 'error');
    toast('error', "Couldn't read the dashboard", 'Click Refresh to try again. Details has the full log.');
    log(`Refresh failed: ${errorText(err)}`, 'error');
  }
}

// ---------- rendering ----------

function showPanelMessage(title: string, text: string): void {
  const body = document.querySelector('main.panel-body')!;
  const box = document.createElement('div');
  box.className = 'empty';
  box.append(Object.assign(document.createElement('b'), { textContent: title }), document.createTextNode(text));
  body.replaceChildren(box);
}

function updateReportLine(): void {
  if (!dashboard) return;
  const total = dashboard.worksheets.length;
  const ticked = dashboard.worksheets.filter((w) => includeInReport.get(w.name)).length;
  document.getElementById('report-line')!.textContent = reportName || template?.title.trim() || dashboard.name;
  const size = (document.getElementById('page-size') as HTMLSelectElement).selectedOptions[0]?.textContent ?? '';
  const orient = (document.getElementById('orientation') as HTMLSelectElement).value;
  document.getElementById('report-sub')!.textContent = `${ticked} of ${total} sheet${total === 1 ? '' : 's'} in the report, ${size} ${orient === 'auto' ? '' : orient}`.trim();
}

function renderFilters(filters: AppliedFilter[]): void {
  const table = document.getElementById('filters')!;
  // compact layout: the folded line says how many there are
  document.getElementById('filters-count')!.textContent = `(${filters.length || 'none'})`;
  if (filters.length === 0) {
    table.replaceChildren(row(['No filters on this dashboard'], 'muted'));
    return;
  }
  table.replaceChildren(
    ...filters.map((f) => {
      const setting = template?.filters[f.field];
      const hidden = setting?.show === false || (template?.showUnfilteredFilters === false && f.isAll);
      const label = fieldLabel(f.field, setting) + (hidden ? ' (not in report)' : '');
      const tr = row([label, f.description], f.isAll || hidden ? 'muted' : '');
      tr.title = `Tableau field: ${f.field}. ${f.kind} filter. Applies to: ${f.sheets.join(', ')}`;
      return tr;
    }),
  );
}

function renderParameters(params: ParameterValue[]): void {
  const table = document.getElementById('parameters')!;
  table.replaceChildren(
    ...(params.length === 0
      ? [row(['No parameters used on this dashboard'], 'muted')]
      : params.map((p) => {
          const setting = template?.parameters[p.name];
          const shown = setting?.show ?? false;
          return row([fieldLabel(p.name, setting) + (shown ? '' : ' (not in report)'), p.value], shown ? '' : 'muted');
        })),
  );
}

/** One row per worksheet: tick (in the report or not), name, size and preview (6a). CSV is in the Export menu. */
function renderSheets(sheets: Worksheet[], previews: Array<SheetData | Error>): void {
  const container = document.getElementById('sheets')!;
  if (sheets.length === 0) {
    const box = document.createElement('div');
    box.className = 'empty';
    box.append(
      Object.assign(document.createElement('b'), { textContent: 'No sheets on this dashboard' }),
      document.createTextNode('Add a worksheet to the dashboard (a table-style sheet works best), then click Refresh.'),
    );
    container.replaceChildren(box);
    updateReportLine();
    return;
  }
  if (!previewsInitialised) {
    // start with the first table sheet's preview open
    const first = sheets.find((s, i) => !(previews[i] instanceof Error) && (previews[i] as SheetData).columns.length > 1);
    if (first) openPreviews.add(first.name);
    previewsInitialised = true;
  }

  container.replaceChildren(
    ...sheets.map((sheet, i) => {
      const data = previews[i];
      const item = document.createElement('div');
      item.className = 'sheet-row';
      const head = document.createElement('div');
      head.className = 'sheet-head';

      if (!includeInReport.has(sheet.name)) {
        // default from the template; sheets it doesn't know: tables in, single-column text sheets out
        const fromTemplate = template?.sheets.find((s) => s.name === sheet.name)?.include;
        includeInReport.set(sheet.name, fromTemplate ?? (!(data instanceof Error) && data.columns.length > 1));
      }
      const label = document.createElement('label');
      const include = Object.assign(document.createElement('input'), { type: 'checkbox', checked: includeInReport.get(sheet.name)! });
      include.addEventListener('change', () => {
        includeInReport.set(sheet.name, include.checked);
        item.classList.toggle('off', !include.checked);
        updateReportLine();
      });
      const name = document.createElement('span');
      name.className = 'sheet-name';
      const reportTitle = template ? sheetTitle(template, sheet.name) : sheet.name;
      name.textContent = reportTitle;
      if (reportTitle !== sheet.name) name.append(' ', Object.assign(document.createElement('small'), { textContent: `(${sheet.name})` }));
      name.title = reportTitle === sheet.name ? sheet.name : `Worksheet "${sheet.name}", titled "${reportTitle}" in the report`;
      label.append(include, name);
      item.classList.toggle('off', !include.checked);

      const meta = document.createElement('span');
      meta.className = 'sheet-meta';
      const tools = document.createElement('span');
      tools.className = 'sheet-tools';
      head.append(label, meta, tools);
      item.appendChild(head);

      if (data instanceof Error) {
        meta.textContent = "couldn't read";
        meta.classList.add('error');
        meta.title = data.message;
        return item;
      }
      const form = sheetSetting(sheet.name)?.layout === 'form';
      const chartOnly = data.chart?.placement === 'only' && !!data.chart.model;
      meta.textContent =
        data.totalRows === 0
          ? 'no rows for these filters'
          : `${data.totalRows.toLocaleString()} ${data.totalRows === 1 ? 'row' : 'rows'}${form ? ', as cards' : ''}${data.chart ? (chartOnly ? ', chart only' : ', with a chart') : ''}`;

      const body = document.createElement('div');
      body.className = 'sheet-body';
      const showPreview = () => {
        const parts: HTMLElement[] = [previewTable(data)];
        if (!data.isComplete) {
          parts.push(Object.assign(document.createElement('p'), { className: 'hint', textContent: `First ${data.rows.length} of ${data.totalRows.toLocaleString()} rows. Exports include all rows.` }));
        }
        if (chartOnly) parts.push(Object.assign(document.createElement('p'), { className: 'hint', textContent: 'Chart only: the exports show the chart without this table (Excel: the chart and the numbers it draws).' }));
        // 5c: the chart where the PDF puts it, above or below the table
        if (data.chart) {
          const figure = previewChart(data.chart);
          if (data.chart.placement === 'below') parts.push(figure);
          else parts.unshift(figure);
        }
        body.replaceChildren(...parts);
      };
      const eye = Object.assign(document.createElement('button'), { type: 'button', className: 'ghost icon-only small preview-toggle', title: 'Show or hide the preview' });
      eye.innerHTML = icon('eye');
      eye.setAttribute('aria-label', `Preview ${reportTitle}`);
      eye.setAttribute('aria-expanded', String(openPreviews.has(sheet.name)));
      eye.addEventListener('click', () => {
        const open = !openPreviews.has(sheet.name);
        if (open) openPreviews.add(sheet.name);
        else openPreviews.delete(sheet.name);
        eye.setAttribute('aria-expanded', String(open));
        body.hidden = !open;
        if (open && !body.childElementCount) showPreview();
      });
      tools.append(eye);

      body.hidden = !openPreviews.has(sheet.name);
      if (!body.hidden) showPreview();
      item.appendChild(body);
      return item;
    }),
  );
  updateReportLine();
}

/**
 * 5c: the sheet's chart in the panel, drawn at the panel's width with the same model as the
 * PDF. The chart library loads on first use.
 */
function previewChart(chart: SheetChart): HTMLElement {
  const figure = document.createElement('figure');
  figure.className = 'preview-chart';
  if (!chart.model && chart.table) {
    // "Tableau visual from the sheet": a text / highlight table
    const t = chart.table;
    const caption = document.createElement('figcaption');
    caption.append(Object.assign(document.createElement('b'), { textContent: t.title }));
    figure.append(caption);
    void import('./charts/crossTable').then(({ crossTableElement }) => figure.append(crossTableElement(t), ...t.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n }))));
    return figure;
  }
  if (!chart.model && chart.picture) {
    // "Tableau visual from the sheet": Tableau's own drawing
    const p = chart.picture;
    const caption = document.createElement('figcaption');
    caption.append(Object.assign(document.createElement('b'), { textContent: p.title }));
    const src = p.captured && p.png ? `data:image/png;base64,${p.png.base64}` : `data:image/svg+xml;charset=utf-8,${encodeURIComponent(p.svg)}`;
    const img = Object.assign(document.createElement('img'), { alt: `Chart: ${p.title}`, src });
    img.style.maxWidth = '100%';
    figure.append(caption, img, ...p.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n })));
    return figure;
  }
  if (!chart.model) {
    figure.appendChild(Object.assign(document.createElement('p'), { className: 'hint warn', textContent: `Chart not drawn: ${chart.problem ?? 'it could not be built'}. The PDF prints the table instead.` }));
    return figure;
  }
  const m = chart.model;
  const caption = document.createElement('figcaption');
  caption.append(Object.assign(document.createElement('b'), { textContent: m.title }));
  if (m.caption) caption.append(Object.assign(document.createElement('small'), { textContent: m.caption }));
  const img = Object.assign(document.createElement('img'), { alt: `Chart: ${m.title}` });
  figure.append(caption, img, ...m.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n })));
  void import('./charts/render')
    .then(({ chartSvg, svgDataUrl }) => {
      // by now the figure is on the page and has a width
      const width = Math.max(280, Math.min(900, figure.clientWidth || 480));
      // panels (5c-5) keep their own height: the preview scrolls
      const { svg } = chartSvg(m, { width, fontSize: 11, maxHeight: m.panels ? undefined : Math.round(m.height * 1.1) });
      img.src = svgDataUrl(svg);
    })
    .catch((err: unknown) => {
      log(`Chart preview failed: ${errorText(err)}`, 'error');
      img.replaceWith(Object.assign(document.createElement('p'), { className: 'hint warn', textContent: "The chart preview couldn't be drawn (Details has the log)." }));
    });
  return figure;
}

/** The first `n` rows of a sheet read (its totals stay as Tableau reported them). */
function firstRows(data: SheetData, n: number): SheetData {
  return data.rows.length <= n ? data : { ...data, rows: data.rows.slice(0, n), isComplete: false };
}

function previewTable(data: SheetData): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'table-wrap';
  const table = document.createElement('table');
  table.className = 'preview';
  const thead = table.createTHead().insertRow();
  for (const c of data.columns) {
    const th = document.createElement('th');
    th.textContent = c.label ?? cleanColumnName(c.name);
    th.title = `Tableau field: ${c.name} (${c.dataType})`;
    thead.appendChild(th);
  }
  const tbody = table.createTBody();
  const negativeRed = !!template?.negativeRed;
  for (const r of data.rows) {
    const tr = tbody.insertRow();
    const rs = rowStyle(data.columns, r); // 5b: same rules as the PDF/Excel
    r.forEach((cell, i) => {
      const td = tr.insertCell();
      td.textContent = cell.text;
      if (typeof cell.value === 'number') td.className = 'num';
      const s = cellStyle(data.columns[i], cell, rs, negativeRed);
      if (s?.color) td.style.color = s.color;
      if (s?.fill) td.style.background = s.fill;
      if (s?.bold) td.style.fontWeight = '600';
    });
  }
  wrap.appendChild(table);
  return wrap;
}

function row(cells: string[], className = ''): HTMLTableRowElement {
  const tr = document.createElement('tr');
  if (className) tr.className = className;
  for (const text of cells) tr.insertCell().textContent = text;
  return tr;
}

function renderEnvironment(): void {
  const env = tableau.extensions.environment;
  const rows: Array<[string, string]> = [
    ['Context', env.context],
    ['Mode', env.mode],
    ['Extensions API', env.apiVersion],
    ['Tableau version', env.tableauVersion],
    ['OS', env.operatingSystem],
    ['Locale', env.locale],
  ];
  document.getElementById('env')!.replaceChildren(
    ...rows.flatMap(([k, v]) => [
      Object.assign(document.createElement('dt'), { textContent: k }),
      Object.assign(document.createElement('dd'), { textContent: v }),
    ]),
  );
  log(`Running in ${env.context} (${env.mode} mode), Tableau ${env.tableauVersion}, API ${env.apiVersion}`, 'ok');
}

// ---------- actions ----------

function setBusy(on: boolean): void {
  busy = on;
  exportMenu?.setEnabled(!on, 'An export is running');
  (document.getElementById('refresh') as HTMLButtonElement).disabled = on;
}

/** Every format in the Export menu: read the ticked sheets + current filters/parameters, check, build, download. */
/**
 * PixelPrint's own area on the dashboard. Tableau moves and resizes only floating objects
 * (Tableau 2021.4+); a tiled one is sized by the dashboard's layout, so there minimize only
 * collapses PixelPrint's content.
 */
function dashboardFrame(dashboard: Dashboard): FrameControl {
  const SIZES = { S: [420, 320], M: [640, 480], L: [900, 640] } as const;
  const MINI = [420, 56] as const;
  const RESTORE_KEY = 'pixelprint.restoreSize';
  const self = () => {
    try {
      const id = tableau.extensions.dashboardObjectId;
      return typeof id === 'number' ? dashboard.getDashboardObjectById(id) : undefined;
    } catch {
      return undefined;
    }
  };
  const place = async (width: number, height: number) => {
    const me = self();
    if (!me?.isFloating) return;
    try {
      await dashboard.moveAndResizeDashboardObjectsAsync([{ dashboardObjectID: me.id, x: me.position.x, y: me.position.y, width, height }]);
    } catch (err) {
      log(`Resize failed: ${errorText(err)}`, 'warn');
      toast('warn', "Couldn't resize PixelPrint", 'This Tableau version may not let extensions resize themselves.');
    }
  };
  return {
    floating: () => self()?.isFloating === true,
    async minimize(on) {
      const me = self();
      if (!me?.isFloating) return;
      if (on) {
        try {
          localStorage.setItem(RESTORE_KEY, JSON.stringify([me.size.width, me.size.height]));
        } catch {
          // restores to Medium instead
        }
        await place(...MINI);
      } else {
        let size: [number, number] = [SIZES.M[0], SIZES.M[1]];
        try {
          const kept = JSON.parse(localStorage.getItem(RESTORE_KEY) ?? 'null') as [number, number] | null;
          if (kept && kept[1] > MINI[1]) size = kept;
        } catch {
          // Medium
        }
        await place(...size);
      }
    },
    resize: (size) => place(SIZES[size][0], SIZES[size][1]),
  };
}

async function exportReport(format: ReportFormat): Promise<void> {
  if (!dashboard || busy) return;
  const label = FORMATS[format].label;
  const sheets = orderedWorksheets().filter((s) => includeInReport.get(s.name));
  if (sheets.length === 0) {
    toast('warn', 'No sheets in the report', 'Tick at least one sheet under "Sheets in the report", then export again.');
    return;
  }

  setBusy(true);
  setStatus(`Exporting ${label}…`, 'busy');
  const progress = startProgress('Checking the report setup…');
  const started = performance.now();
  try {
    const compat = await checkTemplate('export');
    if (blocksExport(compat)) {
      const errors = describeIssues(compat).filter((i) => i.level === 'error');
      errors.forEach((i) => log(`${label} blocked: ${i.text}`, 'error'));
      toast(
        'error',
        `${label} not exported: the report setup is out of date`,
        isAuthoring()
          ? 'A sheet in the report is no longer on this dashboard. Open Configure… and use Fix mapping.'
          : 'A sheet in the report is no longer on this dashboard. Ask the dashboard author to update the report.',
      );
      setStatus('Export blocked', 'error');
      return;
    }
    // Re-read filters/parameters at export time so the report states exactly what it contains.
    const [filters, params] = await Promise.all([readFilters(dashboard), readParameters(dashboard)]);
    const data: SheetData[] = [];
    for (const [i, sheet] of sheets.entries()) {
      const title = template ? sheetTitle(template, sheet.name) : sheet.name;
      progress.step(`Reading "${title}" (${i + 1} of ${sheets.length})…`);
      const setting = sheetSetting(sheet.name);
      const raw = await readSheetAll(sheet);
      const sheetData = applyColumns(raw, setting);
      // 5c: the chart reads every column (one the table hides can still be its x axis): PDF (5c-1),
      // PowerPoint (5c-2), Word (5c-3) and Excel (5c-4)
      if (CHART_FORMATS.has(format)) sheetData.chart = await sheetChart(sheet, raw, setting);
      if (template) sheetData.displayName = title;
      if (format === 'xlsx') logColumnFormats(sheetData);
      data.push(sheetData);
    }
    const issues = checkBeforeRender(data, format);
    for (const issue of issues) log(`${label} check: ${issue.message}`, issue.level);
    reportChartProblems(data, label);

    const env = tableau.extensions.environment;
    const ctx: ReportContext = buildContext(filters, params.values, env.tableauVersion);

    const rows = data.reduce((n, d) => n + d.rows.length, 0);
    progress.step(`Building the ${label} file${format === 'csv' && data.length > 1 ? 's' : ''} (${rows.toLocaleString()} rows)…`);
    await new Promise((r) => setTimeout(r, 0)); // let the status paint before heavy work
    let fileName = `${safeFileName(reportName || ctx.title)} ${timestamp()}.${format}`;
    let summary: string;
    if (format === 'csv') {
      // 6a: plain rows (column settings applied, no groups or totals); one sheet → .csv, several → .zip
      const { blob, zip } = await buildCsvExport(data);
      if (!zip) fileName = `${safeFileName(reportName || data[0].displayName || data[0].sheet)} ${timestamp()}.csv`;
      else fileName = fileName.replace(/\.csv$/, '.zip');
      downloadViaBlobLink(blob, fileName, zip ? 'application/zip' : 'text/csv');
      summary = zip
        ? `${data.length} CSV files in one ZIP, ${Math.round(blob.size / 1024)} KB`
        : `${rows.toLocaleString()} ${rows === 1 ? 'row' : 'rows'}, ${Math.round(blob.size / 1024)} KB`;
    } else if (format === 'xlsx') {
      const { buildWorkbook, XLSX_MIME } = await import('./export/xlsx');
      const buffer = await buildWorkbook(ctx, data);
      downloadViaBlobLink(buffer, fileName, XLSX_MIME);
      // 5c-4: a chart above or below the table has a tab of its own
      const tabCount = data.length + data.filter((d) => d.chart?.model && d.chart.placement !== 'only').length;
      const charts = data.filter((d) => d.chart?.model).length;
      summary = `${tabCount} tab${tabCount === 1 ? '' : 's'}${charts ? `, ${charts} chart${charts === 1 ? '' : 's'}` : ''}, ${Math.round(buffer.byteLength / 1024)} KB`;
    } else if (format === 'docx') {
      // Phase 5e; the Word library loads only when first used
      const { buildDocx, DOCX_MIME } = await import('./export/docx');
      const blob = await buildDocx(ctx, data, pdfOptions());
      downloadViaBlobLink(blob, fileName, DOCX_MIME);
      summary = `${Math.round(blob.size / 1024)} KB${ctx.contents ? '. Word asks to update fields when it opens: choose Yes' : ''}`;
    } else if (format === 'pptx') {
      const { buildPptx, PPTX_MIME } = await import('./export/pptx');
      const blob = await buildPptx(ctx, data);
      downloadViaBlobLink(blob, fileName, PPTX_MIME);
      summary = `${Math.round(blob.size / 1024)} KB`;
    } else {
      // 5c: charts are drawn here (the worker has no fonts to measure with), at the page's width
      await drawCharts(data, ctx, pdfOptions(), progress);
      // 6c: in a Web Worker, so the panel keeps responding during long PDFs
      const { blob, pageCount, where } = await buildPdfOffThread(ctx, data, pdfOptions());
      const problems = await checkPdf(blob, pageCount);
      problems.forEach((p) => log(`PDF check: ${p.message}`, p.level));
      if (problems.some((p) => p.level === 'error')) throw new Error('PDF failed its quality check, so it was not downloaded');
      downloadViaBlobLink(blob, fileName, 'application/pdf');
      summary = `${pageCount} page${pageCount === 1 ? '' : 's'}, ${Math.round(blob.size / 1024)} KB`;
      log(`PDF built in the ${where === 'worker' ? 'background (Web Worker)' : 'page'}`);
    }

    const ms = Math.round(performance.now() - started);
    log(`${label} "${fileName}": ${summary}, ${rows.toLocaleString()} rows, ${ms} ms`, 'ok');
    toast('ok', `${label} exported`, `${summary}. Look in your downloads.`);
    addRecentFile({ name: fileName, format, at: new Date().toISOString(), summary: summary.split('. ')[0] });
    const warn = issues.find((i) => i.level === 'warn');
    if (warn) toast('warn', 'Worth a look', warn.message);
    setStatus('Ready', 'ok');
  } catch (err) {
    const fe = friendlyError(errorText(err));
    toast('error', fe.title, fe.detail);
    setStatus(`${label} export failed`, 'error');
    log(`${label} export failed: ${errorText(err)}`, 'error');
  } finally {
    progress.done();
    setBusy(false);
  }
}

/** A sheet's chart: set up in PixelPrint, or the Tableau visual from the sheet (read now). */
async function sheetChart(sheet: Worksheet, raw: SheetData, setting: SheetSetting | undefined): Promise<SheetChart | undefined> {
  if (setting && fromTableauVisual(setting)) return buildTableauVisual(sheet, raw, setting, chartOptionsFor(template, setting));
  return buildSheetChart(raw, setting, chartOptionsFor(template, setting));
}

/** 5c: the formats that draw charts (5c-1 PDF, 5c-2 PowerPoint, 5c-3 Word, 5c-4 Excel); CSV is data only. */
const CHART_FORMATS = new Set<ReportFormat>(['pdf', 'pptx', 'docx', 'xlsx']);

/** 5c: a sheet whose chart couldn't be built prints its table instead; say so once. */
function reportChartProblems(data: SheetData[], label: string): void {
  for (const d of data.filter((x) => x.chart?.problem)) {
    log(`Chart on "${d.displayName ?? d.sheet}" not drawn: ${d.chart!.problem}`, 'warn');
    toast('warn', `No chart for "${d.displayName ?? d.sheet}"`, `${d.chart!.problem}. The ${label} shows the table.`);
  }
}

/** 5c: draw every sheet's chart for the PDF (the chart library loads only when a sheet has one). */
async function drawCharts(data: SheetData[], ctx: ReportContext, options: PdfOptions, progress: { step(text: string): void }): Promise<void> {
  if (!data.some((d) => d.chart?.model)) return;
  progress.step('Drawing the charts…');
  const started = performance.now();
  const { renderSheetCharts } = await import('./charts/render');
  const layout = pageLayout(options, data);
  renderSheetCharts(data, layout.usableWidth, (name) => sheetChartRoom(layout, ctx, name));
  const drawn = data.filter((d) => d.chart?.svg);
  log(`Charts: ${drawn.map((d) => `"${d.displayName ?? d.sheet}" ${d.chart!.model!.pointCount.toLocaleString()} points, ${Math.round(d.chart!.svg!.length / 1024)} KB`).join('; ')} (${Math.round(performance.now() - started)} ms)`, 'ok');
}

function buildContext(filters: AppliedFilter[], params: ParameterValue[], tableauVersion: string): ReportContext {
  return {
    dashboard: dashboard!.name,
    title: template?.title.trim() || dashboard!.name,
    subtitle: template?.subtitle.trim() ?? '',
    footerText: template?.footerText.trim() ?? '',
    templateRevision: template?.revision ?? 0,
    brandColor: template?.branding.color ?? DEFAULT_BRAND_COLOR,
    logo: template?.branding.logo ?? '',
    negatives: template?.negatives ?? 'tableau',
    negativeRed: template?.negativeRed ?? false,
    coverPage: template?.coverPage ?? false,
    coverNote: template?.coverNote ?? '',
    contents: template?.contents ?? false,
    contentsGroups: template?.contentsGroups ?? true,
    watermark: template?.watermark?.trim() ?? '',
    theme: template?.theme ?? 'classic',
    zeroDash: template?.zeroDash ?? false,
    accountingTotals: template?.accountingTotals ?? false,
    generatedAt: new Date(),
    timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
    filters: template ? templateFilters(template, filters) : filters,
    parameters: template ? templateParameters(template, params) : params,
    tableauVersion,
  };
}

function pdfOptions(): PdfOptions {
  return {
    pageSize: (document.getElementById('page-size') as HTMLSelectElement).value as PdfOptions['pageSize'],
    orientation: (document.getElementById('orientation') as HTMLSelectElement).value as PdfOptions['orientation'],
  };
}

// Diagnostics: show which Excel format each number/date column got, and the Tableau
// texts it was inferred from (one positive and one negative sample when present).
function logColumnFormats(data: SheetData): void {
  data.columns.forEach((col, i) => {
    const cells = data.rows.map((r) => r[i]).filter((c) => c && c.value !== null && c.text !== '');
    const fmt = inferColumnFormat(col.dataType, cells);
    if (!fmt.excelFormat) return;
    const neg = cells.find((c) => typeof c.value === 'number' && c.value < 0);
    const pos = cells.find((c) => typeof c.value !== 'number' || c.value >= 0);
    const samples = [pos, neg].filter(Boolean).map((c) => JSON.stringify(c!.text)).join(' | ');
    log(`Format "${cleanColumnName(col.name)}": ${fmt.excelFormat}  ← ${samples}`);
  });
}

// ---------- template (Configure…) ----------

function sheetSetting(name: string): SheetSetting | undefined {
  return template?.sheets.find((s) => s.name === name);
}

/** Worksheets in the template's report order (sheets the template doesn't know go last). */
function orderedWorksheets(): Worksheet[] {
  if (!dashboard) return [];
  if (!template) return dashboard.worksheets;
  const position = new Map(template.sheets.map((s, i) => [s.name, i]));
  return [...dashboard.worksheets].sort((a, b) => (position.get(a.name) ?? 999) - (position.get(b.name) ?? 999));
}

async function readInventory(db: Dashboard): Promise<Inventory> {
  const [filters, params] = await Promise.all([readFilters(db), readParameters(db)]);
  // The sheet's zone (dashboard object) id keeps its value when the sheet is renamed.
  const zoneIds = new Map(db.objects.filter((o) => o.worksheet).map((o) => [o.worksheet!.name, o.id]));
  const sheets = await Promise.all(
    db.worksheets.map(async (w) => ({
      name: w.name,
      zoneId: zoneIds.get(w.name),
      columns: await readSheetColumns(w),
    })),
  );
  // A field can appear twice (different selections on different sheets): list it once.
  const byField = new Map<string, { id: string; sheets: Set<string> }>();
  for (const f of filters) {
    const entry = byField.get(f.field) ?? { id: f.fieldId, sheets: new Set<string>() };
    f.sheets.forEach((s) => entry.sheets.add(s));
    byField.set(f.field, entry);
  }
  return {
    dashboard: db.name,
    sheets,
    filters: [...byField].map(([field, e]) => ({ field, id: e.id, sheets: [...e.sheets] })),
    parameters: params.values.map((p) => ({ name: p.name, id: p.id, value: p.value })),
  };
}

function savedTemplate(): ReportTemplate | null {
  return parseTemplate(tableau.extensions.settings.get(TEMPLATE_SETTINGS_KEY));
}

async function loadTemplate(): Promise<void> {
  if (!dashboard) return;
  const saved = savedTemplate();
  log(saved ? `Template revision ${saved.revision} loaded` : 'No saved template: using defaults (Configure… to change)', 'ok');
  await checkTemplate('load');
  applyTemplateToPanel();
}

/**
 * Compatibility check (Q6): line the saved template up with the dashboard as it is now.
 * Runs on load and before every export (the workbook may have been edited meanwhile).
 */
async function checkTemplate(when: 'load' | 'export'): Promise<CompatReport> {
  const { template: reconciled, report } = reconcile(savedTemplate(), await readInventory(dashboard!));
  const sheetsChanged = JSON.stringify(reconciled.sheets.map((s) => s.name)) !== JSON.stringify(template?.sheets.map((s) => s.name));
  template = reconciled;
  if (when === 'export' && sheetsChanged) applyTemplateToPanel();
  lastCompat = report;
  renderCompat(report);
  if (when === 'load') {
    const issues = describeIssues(report);
    issues.forEach((i) => log(`Template check: ${i.text}`, i.level));
    if (!issues.length) log('Template check: everything in the template is on this dashboard', 'ok');
  }
  return report;
}

/**
 * The "Template check" box. Authors see problems and automatic fixes; viewers only see it
 * when it stops the export, in their words (they can't fix it).
 */
function renderCompat(report: CompatReport): void {
  const box = document.getElementById('compat')!;
  const blocked = blocksExport(report);
  if (!isAuthoring()) {
    box.hidden = !blocked;
    box.className = 'compat is-error';
    box.querySelector('h2')!.textContent = 'This report needs an update';
    document.getElementById('compat-list')!.replaceChildren(
      Object.assign(document.createElement('li'), { textContent: 'A sheet in the report is no longer on this dashboard, so exports are paused.' }),
    );
    document.getElementById('compat-hint')!.textContent = 'Ask the dashboard author to open Configure… and update the report.';
    return;
  }
  // Orphans whose loss changes nothing (default settings) stay in Details only.
  const shown = describeIssues(report).filter((i) => i.level !== 'info' || i.text.includes('renamed in Tableau'));
  box.hidden = shown.length === 0;
  box.className = blocked ? 'compat is-error' : shown.some((i) => i.level === 'warn') ? 'compat is-warn' : 'compat';
  box.querySelector('h2')!.textContent = blocked ? 'Exports are paused: the report setup is out of date' : 'Template check';
  document.getElementById('compat-list')!.replaceChildren(
    ...shown.map((i) => Object.assign(document.createElement('li'), { className: i.level, textContent: i.text })),
  );
  document.getElementById('compat-hint')!.textContent = 'Fix it in Configure… → Fix mapping, then save the workbook.';
}

/** Template defaults → panel controls. Viewers can still change ticks/page options per export. */
function applyTemplateToPanel(): void {
  if (!template) return;
  includeInReport.clear();
  for (const s of template.sheets) includeInReport.set(s.name, s.include);
  (document.getElementById('page-size') as HTMLSelectElement).value = template.pdf.pageSize;
  (document.getElementById('orientation') as HTMLSelectElement).value = template.pdf.orientation;
  applyBrand(template.branding.color); // 6d: the panel takes the report's brand colour
  updateReportLine();
}

async function openConfigure(): Promise<void> {
  if (!dashboard) return;
  if (!isAuthoring()) {
    toast('info', 'Configure is for authors', 'Open the dashboard in edit mode to change the report.');
    return;
  }
  setStatus('Opening Configure…', 'busy');
  const inventory = await readInventory(dashboard);
  const { template: current, report } = reconcile(savedTemplate(), inventory);
  // 6b: a small sample of each sheet + the current filters, for the dialog's Proof view.
  // 5c: sheets that could carry a chart (a number and something to put on the x axis) send
  // more rows for the Proof's chart, within a budget that keeps the dialog's payload small.
  const samples: Record<string, SheetData> = {};
  const chartSamples: Record<string, SheetData> = {};
  let budget = PROOF_CHART_CELLS;
  for (const w of dashboard.worksheets) {
    try {
      const cols = inventory.sheets.find((s) => s.name === w.name)?.columns ?? [];
      const chartable = cols.some((c) => c.dataType === 'int' || c.dataType === 'float') && cols.some((c) => c.dataType !== 'int' && c.dataType !== 'float');
      const read = await readSheetPreview(w, chartable && budget > 0 ? PROOF_CHART_ROWS : PROOF_SAMPLE_ROWS);
      samples[w.name] = firstRows(read, PROOF_SAMPLE_ROWS);
      if (read.rows.length > PROOF_SAMPLE_ROWS && budget > 0) {
        chartSamples[w.name] = read;
        budget -= read.rows.length * Math.max(1, read.columns.length);
      }
    } catch {
      // a sheet that can't be read just has no proof
    }
  }
  // 5c-5: each sheet's design, so Configure can suggest a chart that looks like it
  const specs: Record<string, SheetSpec> = {};
  for (const w of dashboard.worksheets) {
    const spec = await readSheetSpec(w);
    if (spec) specs[w.name] = spec;
  }
  const [filters, params] = await Promise.all([readFilters(dashboard), readParameters(dashboard)]);
  const request: ConfigureRequest = {
    template: current,
    inventory,
    report,
    samples,
    chartSamples,
    specs,
    context: { filters, parameters: params.values, tableauVersion: tableau.extensions.environment.tableauVersion },
  };
  setStatus('Ready', 'ok');

  let result: ConfigureResult;
  try {
    // Next to index.html, wherever it's hosted (a GitHub Pages sub-folder has no dialog.html at the origin root).
    const dialogUrl = new URL('dialog.html', window.location.href);
    dialogUrl.search = new URLSearchParams(location.search).has('mock') ? '?mock' : '';
    // inside the PixelPrint window (itself a Tableau popup, and Tableau shows one at a time),
    // Configure opens on top of the window's page instead
    const reply = IN_WINDOW
      ? await showInPage(dialogUrl.href, JSON.stringify(request), 1100, 780)
      : await tableau.extensions.ui.displayDialogAsync(dialogUrl.href, JSON.stringify(request), {
          width: 1100,
          height: 780,
          dialogStyle: tableau.DialogStyle.Modal,
        });
    result = JSON.parse(reply) as ConfigureResult;
  } catch (err) {
    // Closing the dialog with its own X button rejects the promise: treat as cancel.
    log(`Configure closed without saving (${errorText(err)})`, 'warn');
    return;
  }
  if (result.action !== 'save') {
    log('Configure cancelled');
    return;
  }

  const next: ReportTemplate = { ...result.template, revision: current.revision + 1, savedAt: new Date().toISOString() };
  try {
    tableau.extensions.settings.set(TEMPLATE_SETTINGS_KEY, JSON.stringify(next));
    await tableau.extensions.settings.saveAsync(); // lives in the workbook: save the workbook to keep it
    await checkTemplate('load'); // re-check: the panel box clears once everything is fixed
    applyTemplateToPanel();
    log(`Template revision ${next.revision} saved (${JSON.stringify(next).length.toLocaleString()} characters). Save the workbook to keep it`, 'ok');
    toast('ok', 'Report setup saved', 'Save the workbook (Ctrl+S) to keep it.');
    await refresh('template saved');
  } catch (err) {
    toast('error', "The report setup wasn't saved", 'Tableau only saves settings while the dashboard is in edit mode. Try again in edit mode.');
    log(`Saving the template failed: ${errorText(err)}`, 'error');
  }
}

void lastCompat;
void start();
