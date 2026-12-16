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
import { matchColumn, readSheetSpec, type SheetSpec, type SpecField } from './charts/suggest';
import { buildTableauVisual, fromTableauVisual } from './charts/tableauVisual';
import { isPlainTable } from './charts/plainTable';
import { captureSheet, forgetImages, helperRunning, imageSvg, workbookName } from './tableau/viewImage';
import { cleanDashboardImage, pixelprintZones } from './tableau/cleanDashboard';
import { duplicateReport, getReport, keepFile, listReports, NameTaken, renameReport, retitled, saveReport, storeKind, StoreOffline, type FileFormat, type SavedReport, type LayoutBlock, type Orientation, type PageSize, type ReportLayout, type ReportSetup, type ShowAs } from './app/store';
import { pageLayout, sheetChartRoom } from './report/page';
import { applyBrand } from './ui/brand';
import { friendlyError, startProgress, toast } from './ui/feedback';
import { icon, iconEl } from './ui/icons';
import { chartPreview as previewChart, tablePreview } from './ui/preview';
import { mountBuilder, type BlockContent, type Builder } from './builder/builder';
import { autoLayout, cleanLayout, contentsOf, emptyLayout, readingOrder } from './builder/model';
import { drawPlacedCharts, placedBlocks, planPlaced, type PlacedSource } from './export/placed';
import { defaultColumn } from './report/template';
import { applyReportFilters, describeFilter, fieldInfos, filtersOn, type ReportFilter } from './report/reportFilters';
import { defaultAgg, isDateType, isNumberType } from './charts/model';
import { suggestFromSpec } from './charts/suggest';
import { describeTableauVisual } from './charts/tableauVisual';
import { FORMATS, setupExportMenu, setupSizeModes, type ReportFormat } from './ui/panelChrome';
import { setupGuide } from './ui/guide';
import { canSchedule, SCHEDULE_ONLY_PUBLISHED, setTableauContext, tableauContext } from './app/where';
import { addRecentFile, openWindowScreen, reopenEntry, showEntry, signOutInZone, type ExportButtonControl, type FrameControl, type WindowScreen, type ZoneMode } from './app/entry';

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
/** The report being built (Create report / a saved report): exports are kept in its folder. */
let currentReport: ReportSetup | undefined;
/** The whole dashboard as a full-page picture, first in the report (PDF, PowerPoint, Word, Excel). */
let dashboardPicture = false;
/** The sheets and previews last read (the visual cards re-draw from them when one is selected). */
let lastSheets: Worksheet[] = [];
let lastPreviews: Array<SheetData | Error> = [];
/** The visual cards' pictures: Tableau's image through the helper ('dashboard' or the sheet's name); null = none. */
const thumbs = new Map<string, string | null>();
let thumbsLoading = false;
/** The report builder, while a report is open (it replaces the panel's sheet list). */
let builder: Builder | undefined;
/** The dashboard's Export button: the saved report it exports, laid out as saved (no builder in the zone). */
let headless: ReportLayout | undefined;
/** The report being exported: the builder's pages, else the Export button's saved report. */
const activeLayout = (): ReportLayout | undefined => builder?.layout() ?? headless;
/** Each sheet's rows as last read (the builder draws its blocks from them). */
const rawPreviews = new Map<string, SheetData>();
/** The dashboard's inventory, kept until the dashboard changes (filters, parameters, Refresh). */
let inventoryNow: Promise<Inventory> | undefined;
const inventory = (): Promise<Inventory> => {
  if (!inventoryNow) {
    const p = readInventory(dashboard!);
    inventoryNow = p;
    p.catch(() => inventoryNow === p && (inventoryNow = undefined));
  }
  return inventoryNow;
};
/** Each sheet's design (Rows, Columns, Marks), read once: suggests charts, explains Tableau visuals. */
const specs = new Map<string, Promise<SheetSpec | undefined>>();
let saveTimer = 0;
/** PixelPrint's own zones (left out of the dashboard picture): this page's, or the one that opened this window. */
const pixelprintZoneIds: number[] = [];

/** PixelPrint's zone ids: the one that opened this window, and this page's own. */
function ownZoneIds(): number[] {
  const own = (tableau.extensions as { dashboardObjectId?: number }).dashboardObjectId;
  return typeof own === 'number' ? [...pixelprintZoneIds, own] : pixelprintZoneIds;
}

/** Tableau's picture of the dashboard without PixelPrint in it (`forExport`: a floating PixelPrint is hidden for it). */
function dashboardShot(forExport = false) {
  if (!dashboard) return Promise.resolve(undefined);
  return cleanDashboardImage(dashboard, ownZoneIds(), forExport);
}

/** What a dashboard shows that a report can't take from it: Tableau doesn't give their content to extensions. */
const NOT_IN_REPORTS = new Set(['quick-filter', 'parameter-control', 'page-filter', 'legend', 'title', 'text', 'image', 'web-page', 'extension']);

/**
 * "Dashboard layout": the dashboard's worksheet zones where Tableau draws them, without PixelPrint's own
 * zones and hidden ones. A zone Tableau gives no position or size for keeps them undefined (the builder then
 * sets the sheets out by itself). The builder fits the zones' own extent, not the dashboard's size: what the
 * report leaves out along an edge (PixelPrint's strip, a title, legends) leaves no empty band on the page.
 */
function dashboardZones() {
  if (!dashboard) return undefined;
  const mine = new Set(pixelprintZones(dashboard, ownZoneIds()).map((z) => z.id));
  const shown = dashboard.objects.filter((o) => !mine.has(o.id) && o.isVisible !== false);
  const num = (n: unknown) => (typeof n === 'number' && Number.isFinite(n) ? n : undefined);
  const zones = shown
    .filter((o) => String(o.type) === 'worksheet' && o.worksheet?.name)
    .map((o) => ({ id: o.id, sheet: o.worksheet!.name, x: num(o.position?.x), y: num(o.position?.y), width: num(o.size?.width), height: num(o.size?.height), floating: !!o.isFloating }));
  return { zones, others: shown.filter((o) => NOT_IN_REPORTS.has(String(o.type))).length };
}

/** Tableau Desktop (or Tableau Public's desktop app, or a context Tableau doesn't say): where the helper can run. */
function onDesktop(): boolean {
  const where = tableauContext();
  return !where || where === 'desktop' || where === 'public-desktop';
}

/** On Tableau Desktop: whether PixelPrint's helper answered when last asked (undefined: not asked yet). */
let helperUp: boolean | undefined;
let helperWatch = false;
const HELPER_NEEDED = "Needs PixelPrint's helper running on this computer: use Dashboard layout";
/** Ask whether the helper runs (Desktop only); the builder's cards follow when the answer changes. */
function checkHelper(): void {
  if (!onDesktop()) return;
  void helperRunning().then((up) => {
    if (up === helperUp) return;
    helperUp = up;
    builder?.relayout();
  });
}

/**
 * Why the dashboard picture can't be added here: only Tableau Desktop (and Tableau Public's desktop app) has
 * PixelPrint's helper next to it to draw it, and only while the helper runs (checkHelper). Undefined where it can.
 */
function pictureOff(): string | undefined {
  const where = tableauContext();
  if (!where || where === 'desktop' || where === 'public-desktop') return helperUp === false ? HELPER_NEEDED : undefined;
  const name = where === 'cloud' ? 'Tableau Cloud' : where === 'server' ? 'Tableau Server' : where === 'public-web' ? 'Tableau Public' : 'a published dashboard';
  return `Not available on ${name} yet: use Dashboard layout`;
}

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
    // the zone's id goes along: the window leaves PixelPrint out of the dashboard picture
    const reply = await tableau.extensions.ui.displayDialogAsync(url.href, JSON.stringify({ email, screen, zoneId: tableau.extensions.dashboardObjectId, context: tableauContext() }), { ...size, dialogStyle: tableau.DialogStyle.Window });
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

/** The page is ready to be seen: the loading screen goes. */
function booted(): void {
  document.body.classList.remove('booting');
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

  // Desktop or a published dashboard (Cloud / Server): scheduling is offered on published ones only
  setTableauContext(tableau.extensions.environment?.context);
  log(`PixelPrint runs in: ${tableauContext() ?? 'unknown'} (scheduling ${canSchedule() ? 'available' : 'not available'})`);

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
      const sent = JSON.parse(windowPayload || '{}') as { email?: string; screen?: WindowScreen; zoneId?: number; context?: string };
      if (typeof sent.zoneId === 'number') pixelprintZoneIds.push(sent.zoneId);
      // the window's own environment should say the same; the zone's word if it doesn't say
      if (!tableauContext() && sent.context) setTableauContext(sent.context);
      email = sent.email ?? '';
      screen = sent.screen ?? 'home';
    } catch {
      email = '';
    }
    document.body.classList.add('in-window');
    // (the loading screen goes once Home or the report is up, below)
    fitWindowToScreen();
    showEntry({
      mode: 'window',
      dashboard: dashboard.name,
      email,
      screen,
      onOpenPanel: () => {
        currentReport = undefined;
        reportName = undefined;
        openSeq++;
        hideBuilder();
        log('Export panel opened from Home');
        updateReportLine();
      },
      onOpenReport: (setup) => openReport(setup),
      listSheets: () => dashboard?.worksheets.map((w) => w.name) ?? [],
      pageDefaults: () => ({
        pageSize: (document.getElementById('page-size') as HTMLSelectElement).value as PageSize,
        orientation: (document.getElementById('orientation') as HTMLSelectElement).value as Orientation,
      }),
      suggestReportName: () => suggestReportName(dashboard?.name ?? ''),
      onSignOut: () => tableau.extensions.ui.closeDialog(JSON.stringify({ action: 'signout' })),
    });
    booted();
    // the window takes the focus as it opens: its first click then reaches the page (an
    // unfocused window can spend a click just coming to the front, so Next needed two)
    window.focus();
    (document.activeElement as HTMLElement | null)?.focus?.();
  } else {
    // the toolbar: each action opens the window at its screen; recent files below
    showEntry({ mode: 'zone', dashboard: dashboard.name, onOpenPanel: () => undefined, onOpenWindow: (s) => void openWindow(s), frame: dashboardFrame(dashboard), exportButton: exportButtonControl() });
    booted();
  }
  const homeButton = document.getElementById('home') as HTMLButtonElement;
  homeButton.innerHTML = '<svg class="icon" viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3.5 11 12 4l8.5 7"/><path d="M5.5 9.5V20h13V9.5"/></svg>';
  homeButton.hidden = false;
  homeButton.addEventListener('click', () => void leaveReport(reopenEntry));
  // closing the window with unsaved changes: the browser asks
  window.addEventListener('beforeunload', (e) => {
    if (builder && dirty) e.preventDefault();
  });

  renderEnvironment();
  exportMenu = setupExportMenu((f) => void exportReport(f));
  document.getElementById('vis-all')!.addEventListener('click', () => {
    for (const w of dashboard!.worksheets) includeInReport.set(w.name, true);
    dashboardPicture = true;
    renderSheets(lastSheets, lastPreviews);
  });
  document.getElementById('vis-none')!.addEventListener('click', () => {
    for (const w of dashboard!.worksheets) includeInReport.set(w.name, false);
    dashboardPicture = false;
    renderSheets(lastSheets, lastPreviews);
  });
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
    inventoryNow = undefined; // the dashboard changed: read it again when asked
    forgetImages(); // and Tableau's pictures of it
    const [filters, params] = await Promise.all([readFilters(dashboard), readParameters(dashboard)]);
    const sheets = orderedWorksheets();
    const inBuilder = !!builder;
    // the sheets are read side by side (a few at a time), not one after another
    const previews: Array<SheetData | Error> = new Array(sheets.length);
    let next = 0;
    let done = 0;
    const worker = async () => {
      while (next < sheets.length) {
        const i = next++;
        if (!busy && run === refreshRun) setStatus(`Reading the dashboard… ${done + 1} of ${sheets.length}`, 'busy');
        const sheet = sheets[i];
        const setting = sheetSetting(sheet.name);
        // the old panel's charts; the builder draws its own (and the panel is redone when it closes)
        const chart = wantsChart(setting) && !inBuilder;
        // 5c: a chart needs more than the table preview's first rows to be right (the builder: any block may be a chart)
        previews[i] = await readSheetPreview(sheet, chart || inBuilder ? CHART_PREVIEW_ROWS : PREVIEW_ROWS)
          .then(async (raw) => {
            rawPreviews.set(sheet.name, raw);
            const d = applyColumns(firstRows(raw, PREVIEW_ROWS), setting);
            if (chart) d.chart = await sheetChart(sheet, raw, setting);
            return d;
          })
          .catch((err: unknown) => new Error(errorText(err)));
        done++;
      }
    };
    // the dashboard's zone never shows the panel (its landing, toolbar or Export button covers it):
    // its sheets aren't read or drawn there; an Export reads what it needs when clicked
    if (IN_WINDOW) await Promise.all(Array.from({ length: Math.min(4, sheets.length) }, worker));
    if (run !== refreshRun) return; // a newer refresh started meanwhile

    renderFilters(filters);
    renderParameters(params.values);
    if (IN_WINDOW) renderSheets(sheets, previews);
    builder?.refreshData();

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
  document.getElementById('report-sub')!.textContent = `${ticked} of ${total} sheet${total === 1 ? '' : 's'}${dashboardPicture ? ' + the dashboard picture' : ''} in the report, ${size} ${orient === 'auto' ? '' : orient}`.trim();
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

/**
 * The Build page's visual cards: the dashboard (a full-page picture) and each worksheet, with
 * Tableau's picture of it when the helper can get one, and a Select button. Selected ones are
 * listed below ("In the report") with their previews and settings.
 */
function renderVisualCards(sheets: Worksheet[], previews: Array<SheetData | Error>): void {
  const grid = document.getElementById('visual-cards')!;
  const ICON_DASHBOARD = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="4" width="17" height="16" rx="2"/><path d="M3.5 9h17M11 9v11M14 12.5h3.5M14 16h3.5"/></svg>';
  const ICON_CHART = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="12" width="4" height="8.5" rx="1"/><rect x="10" y="7.5" width="4" height="13" rx="1"/><rect x="16.5" y="3.5" width="4" height="17" rx="1"/></svg>';
  const ICON_TABLE = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="4.5" width="17" height="15" rx="1.5"/><path d="M3.5 9.5h17M3.5 14.5h17M9.5 9.5v10"/></svg>';
  const card = (key: string, title: string, meta: string, on: boolean, fallback: string, toggle: () => void) => {
    const el = document.createElement('article');
    el.className = `vis-card${on ? ' on' : ''}${key === 'dashboard' ? ' board' : ''}`;
    el.dataset.thumb = key;
    const pic = document.createElement('div');
    pic.className = 'vis-thumb';
    pic.innerHTML = thumbHtml(key, fallback);
    const body = document.createElement('div');
    body.className = 'vis-body';
    body.append(Object.assign(document.createElement('b'), { textContent: title, title }), Object.assign(document.createElement('small'), { textContent: meta }));
    const button = Object.assign(document.createElement('button'), { type: 'button', className: 'vis-select' });
    button.setAttribute('aria-pressed', String(on));
    button.innerHTML = on ? `${icon('check')} Selected` : 'Select';
    el.append(pic, body, button);
    el.addEventListener('click', toggle);
    return el;
  };
  const cards: HTMLElement[] = [];
  if (dashboard) {
    cards.push(
      card('dashboard', dashboard.name, 'The whole dashboard, as one page', dashboardPicture, ICON_DASHBOARD, () => {
        dashboardPicture = !dashboardPicture;
        renderSheets(lastSheets, lastPreviews);
      }),
    );
  }
  sheets.forEach((sheet, i) => {
    const data = previews[i];
    const on = includeInReport.get(sheet.name) ?? false;
    const title = template ? sheetTitle(template, sheet.name) : sheet.name;
    const meta = data instanceof Error ? "Couldn't read it" : data.totalRows === 0 ? 'No rows for these filters' : `${data.totalRows.toLocaleString()} ${data.totalRows === 1 ? 'row' : 'rows'}${data.chart ? ', with a chart' : ''}`;
    const fallback = !(data instanceof Error) && (data.chart || data.columns.length <= 2) ? ICON_CHART : ICON_TABLE;
    cards.push(
      card(sheet.name, title, meta, on, fallback, () => {
        includeInReport.set(sheet.name, !on);
        renderSheets(lastSheets, lastPreviews);
      }),
    );
  });
  grid.replaceChildren(...cards);
  const picked = sheets.filter((s) => includeInReport.get(s.name)).length + (dashboardPicture ? 1 : 0);
  document.getElementById('vis-count')!.textContent = `${picked} of ${sheets.length + (dashboard ? 1 : 0)} selected`;
  void loadThumbs();
}

/** A card's picture: Tableau's image once loaded, else the kind's icon. */
function thumbHtml(key: string, fallback: string): string {
  const url = thumbs.get(key);
  if (url) return `<img alt="" src="${url}" />`;
  return `<span class="vis-ph">${fallback}<small>${thumbs.has(key) ? 'No preview' : 'Loading preview…'}</small></span>`;
}

/** Tableau's pictures of the visuals, one at a time (each is Tableau drawing the view). */
async function loadThumbs(): Promise<void> {
  if (thumbsLoading || !dashboard) return;
  thumbsLoading = true;
  try {
    const keys = ['dashboard', ...dashboard.worksheets.map((w) => w.name)].filter((k) => !thumbs.has(k));
    for (const key of keys) {
      const shot = key === 'dashboard' ? await dashboardShot() : await captureSheet(key);
      thumbs.set(key, shot ? `data:image/png;base64,${shot.base64}` : null);
      const box = document.querySelector<HTMLElement>(`.vis-card[data-thumb="${CSS.escape(key)}"] .vis-thumb`);
      if (box) {
        if (shot) box.innerHTML = thumbHtml(key, '');
        else box.querySelector('small')?.replaceChildren('No preview');
      }
    }
  } finally {
    thumbsLoading = false;
  }
}

/** The first row of the sheet list: the whole dashboard as a full-page picture, ticked or not. */
function dashboardPictureRow(): HTMLElement {
  const item = document.createElement('div');
  item.className = 'sheet-row board-row';
  item.classList.toggle('off', !dashboardPicture);
  const head = document.createElement('div');
  head.className = 'sheet-head';
  const label = document.createElement('label');
  const box = Object.assign(document.createElement('input'), { type: 'checkbox', checked: dashboardPicture });
  box.addEventListener('change', () => {
    dashboardPicture = box.checked;
    renderSheets(lastSheets, lastPreviews);
  });
  label.append(box, Object.assign(document.createElement('span'), { className: 'sheet-name', textContent: 'Dashboard picture' }));
  const meta = Object.assign(document.createElement('span'), {
    className: 'sheet-meta',
    textContent: 'The whole dashboard as one page, first in PDF, PowerPoint, Word and Excel',
  });
  head.append(label, meta);
  item.append(head);
  return item;
}

/** One row per worksheet: tick (in the report or not), name, size and preview (6a). CSV is in the Export menu. */
function renderSheets(sheets: Worksheet[], previews: Array<SheetData | Error>): void {
  lastSheets = sheets;
  lastPreviews = previews;
  const container = document.getElementById('sheets')!;
  sheets.forEach((sheet, i) => {
    if (includeInReport.has(sheet.name)) return;
    // default from the template; sheets it doesn't know: tables in, single-column text sheets out
    const data = previews[i];
    const fromTemplate = template?.sheets.find((s) => s.name === sheet.name)?.include;
    includeInReport.set(sheet.name, fromTemplate ?? (!(data instanceof Error) && data.columns.length > 1));
  });
  renderVisualCards(sheets, previews);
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

  const chosen = sheets.map((sheet, i) => ({ sheet, data: previews[i] })).filter(({ sheet }) => includeInReport.get(sheet.name));
  if (!chosen.length && !dashboardPicture) {
    const box = document.createElement('div');
    box.className = 'empty';
    box.append(Object.assign(document.createElement('b'), { textContent: 'Nothing in the report yet' }), document.createTextNode('Select visuals above to add them.'));
    container.replaceChildren(box);
    updateReportLine();
    return;
  }
  container.replaceChildren(
    ...(dashboardPicture ? [dashboardPictureRow()] : []),
    ...chosen.map(({ sheet, data }) => {
      const item = document.createElement('div');
      item.className = 'sheet-row';
      const head = document.createElement('div');
      head.className = 'sheet-head';

      const label = document.createElement('label');
      const include = Object.assign(document.createElement('input'), { type: 'checkbox', checked: true, title: 'Untick to take it out of the report' });
      include.addEventListener('change', () => {
        includeInReport.set(sheet.name, include.checked);
        renderSheets(lastSheets, lastPreviews); // its card is unselected, its row goes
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

/** The first `n` rows of a sheet read (its totals stay as Tableau reported them). */
function firstRows(data: SheetData, n: number): SheetData {
  return data.rows.length <= n ? data : { ...data, rows: data.rows.slice(0, n), isComplete: false };
}

/** The sheet's rows as the panel shows them (the report's colour rules applied). */
function previewTable(data: SheetData): HTMLElement {
  return tablePreview(data, !!template?.negativeRed);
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
// ---------------------------------------------------------------- the dashboard's Export button
// PixelPrint collapsed to one Export button on the dashboard, exporting one of up to three saved reports (the dashboard's author picks
// them). Both live in the extension's workbook settings, so everyone who opens the dashboard gets the button; a viewer's
// own choice (expand, collapse) is kept in their browser, as Tableau lets only authors change the workbook.
const EXPORT_REPORT_KEY = 'pixelprint.exportReport';
const ZONE_MODE_KEY = 'pixelprint.zoneMode';
const EXPORT_MAX = 3; // reports the Export button offers

function readSetting(key: string): string | undefined {
  try {
    return tableau.extensions.settings.get(key) ?? undefined;
  } catch {
    return undefined;
  }
}

/** Into the workbook (kept once the workbook is saved or published); false where Tableau doesn't allow it (viewing). */
async function writeSetting(key: string, value: string | undefined): Promise<boolean> {
  try {
    const s = tableau.extensions.settings;
    if (value === undefined) s.erase(key);
    else s.set(key, value);
    await s.saveAsync();
    return true;
  } catch (err) {
    log(`"${key}" not kept in the workbook: ${errorText(err)}`, 'warn');
    return false;
  }
}

function zoneModeLocal(): ZoneMode | undefined {
  try {
    const v = localStorage.getItem(`${ZONE_MODE_KEY}|${dashboard?.name ?? ''}`);
    return v === 'button' || v === 'full' ? v : undefined;
  } catch {
    return undefined;
  }
}

/** The saved reports the Export button offers (up to EXPORT_MAX, the first is its default): a list, or one report as kept before. */
function exportReports(): Array<{ id: string; name: string }> {
  try {
    const v = JSON.parse(readSetting(EXPORT_REPORT_KEY) ?? 'null') as unknown;
    const ok = (r: unknown): r is { id: string; name: string } => !!r && typeof (r as { id?: unknown }).id === 'string' && typeof (r as { name?: unknown }).name === 'string';
    return (Array.isArray(v) ? v : [v]).filter(ok).slice(0, EXPORT_MAX).map((r) => ({ id: r.id, name: r.name }));
  } catch {
    return [];
  }
}

function exportButtonControl(): ExportButtonControl {
  return {
    reports: exportReports,
    max: EXPORT_MAX,
    canChoose: () => isAuthoring(),
    async choices() {
      const { reports } = await listReports({ files: false }); // names only
      return reports
        .filter((r) => !r.dashboard || r.dashboard === dashboard?.name)
        .sort((a, b) => a.name.localeCompare(b.name))
        .map((r) => ({ id: r.id, name: r.name }));
    },
    async choose(reports) {
      const list = reports.slice(0, EXPORT_MAX);
      if (!(await writeSetting(EXPORT_REPORT_KEY, list.length ? JSON.stringify(list) : undefined))) throw new Error("Tableau didn't let PixelPrint change this workbook. Open the dashboard for editing (Tableau Desktop, or Edit on Tableau Cloud).");
      log(`Export button: offers ${list.map((r) => `"${r.name}"`).join(', ') || 'no report'}`, 'ok');
    },
    mode: () => zoneModeLocal() ?? (readSetting(ZONE_MODE_KEY) === 'button' ? 'button' : 'full'),
    async setMode(mode) {
      try {
        localStorage.setItem(`${ZONE_MODE_KEY}|${dashboard?.name ?? ''}`, mode);
      } catch {
        // the workbook's setting only
      }
      if (isAuthoring()) await writeSetting(ZONE_MODE_KEY, mode);
    },
    run: (format, id) => exportChosenReport(format, id),
  };
}

/**
 * The Export button: the chosen saved report, exported as the builder would (its pages, options and filters), with
 * the dashboard's filters as they are now. Messages go to the button (relayFeedback, set by the zone).
 */
async function exportChosenReport(format: ReportFormat, id: string): Promise<void> {
  if (!dashboard) throw new Error('Not connected to Tableau.');
  const ref = exportReports().find((r) => r.id === id);
  if (!ref) throw new Error('This report is no longer offered by the button. Open PixelPrint to choose again.');
  let report: SavedReport;
  try {
    report = await getReport(ref.id);
  } catch {
    throw new Error(`The report "${ref.name}" isn't saved in this workbook any more. Open PixelPrint to choose another.`);
  }
  const layout = cleanLayout(report.layout) ?? autoLayout(report.sheets, report.dashboardPicture, defaultShow);
  currentReport = { ...report, layout };
  reportName = report.name;
  (document.getElementById('page-size') as HTMLSelectElement).value = report.pageSize;
  (document.getElementById('orientation') as HTMLSelectElement).value = report.orientation;
  headless = layout;
  try {
    await exportReport(format);
  } finally {
    headless = undefined;
    currentReport = undefined;
    reportName = undefined;
  }
}

/**
 * PixelPrint's own area on the dashboard. Tableau moves and resizes only floating objects
 * (Tableau 2021.4+); a tiled one is sized by the dashboard's layout, so there minimize only
 * collapses PixelPrint's content.
 */
function dashboardFrame(dashboard: Dashboard): FrameControl {
  const SIZES = { S: [420, 320], M: [640, 480], L: [900, 640] } as const;
  const MINI = [420, 56] as const;
  const BUTTON = [252, 40] as const; // the Export button, its format menu and the way back
  const BUTTON_PICK = [252, 74] as const; // ... with the list of reports above it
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
  /** Shrink to `small` (keeping the size to come back to), or back to that size (Medium if none was kept). */
  const collapse = async (on: boolean, small: readonly [number, number]) => {
    const me = self();
    if (!me?.isFloating) return;
    if (on) {
      // the size to come back to: not a collapsed one (minimized bar or Export button)
      if (me.size.height > 120) {
        try {
          localStorage.setItem(RESTORE_KEY, JSON.stringify([me.size.width, me.size.height]));
        } catch {
          // restores to Medium instead
        }
      }
      await place(...small);
    } else {
      let size: [number, number] = [SIZES.M[0], SIZES.M[1]];
      try {
        const kept = JSON.parse(localStorage.getItem(RESTORE_KEY) ?? 'null') as [number, number] | null;
        if (kept && kept[1] > 120) size = kept;
      } catch {
        // Medium
      }
      await place(...size);
    }
  };
  return {
    floating: () => self()?.isFloating === true,
    minimize: (on) => collapse(on, MINI),
    exportButton: (on, pick) => collapse(on, pick ? BUTTON_PICK : BUTTON),
    resize: (size) => place(SIZES[size][0], SIZES[size][1]),
  };
}

/**
 * Open a report in the panel: a new one (from Create report) is saved first, in the project
 * folder through the helper; a saved one opens as it was. Its name, page and visuals are set here.
 */
async function openReport(setup: ReportSetup): Promise<void> {
  if (!dashboard) return;
  let report: ReportSetup = { ...setup, dashboard: dashboard.name };
  if (!setup.id) {
    report = { ...report, options: report.options ?? { title: report.name } };
    try {
      report = (await saveReport(report)).report;
      log(`Report "${report.name}" saved (${report.id})`, 'ok');
      workbookSaveHint();
    } catch (err) {
      if (err instanceof NameTaken) throw err; // back to the name step, which says so
      // still build it; it just isn't kept
      log(`Report "${report.name}" not saved: ${errorText(err)}`, 'warn');
      toast('warn', 'Report not saved', err instanceof StoreOffline ? err.message : `It can still be exported. ${errorText(err)}`);
    }
  }
  // the builder's pages: saved ones; a report from before the builder gets its visuals laid out;
  // a new report starts with one empty page
  const layout = cleanLayout(report.layout) ?? (setup.id ? autoLayout(report.sheets, report.dashboardPicture, defaultShow) : emptyLayout());
  currentReport = { ...report, layout, options: report.options ?? (setup.id ? undefined : { title: report.name }) };
  openSeq++;
  reportName = report.name;
  const missing = contentsOf(layout).sheets.filter((n) => !dashboard!.worksheets.some((w) => w.name === n));
  if (missing.length) toast('warn', 'Some visuals are no longer on this dashboard', missing.join(', '));
  (document.getElementById('page-size') as HTMLSelectElement).value = report.pageSize;
  (document.getElementById('orientation') as HTMLSelectElement).value = report.orientation;
  followLayout(layout);
  dirty = false;
  showBuilder(layout);
  void refresh(`report "${report.name}" opened`);
}

/** The toolbar's settings button says what it opens (in the builder: only the filters and parameters). */
function configureTitle(text: string): void {
  const b = document.getElementById('configure');
  if (!b) return;
  b.title = text;
  b.setAttribute('aria-label', text);
}

/** The panel's ticks follow the builder's pages (the old panel and the exports read them). */
function followLayout(layout: ReportLayout): void {
  const { sheets, dashboardPicture: picture } = contentsOf(layout);
  dashboardPicture = picture;
  includeInReport.clear();
  for (const w of dashboard?.worksheets ?? []) includeInReport.set(w.name, sheets.includes(w.name));
  updateReportLine();
}

/** The report builder in place of the panel's lists. */
function showBuilder(layout: ReportLayout): void {
  const host = document.getElementById('builder')!;
  document.querySelector<HTMLElement>('main.panel-body')!.hidden = true;
  host.hidden = false;
  configureTitle('Configure the report');
  document.getElementById('configure')!.hidden = true;
  builder?.destroy(); // a report opened over another
  // the builder's exports read their own visuals' rows: they needn't wait for the panel's first read
  if (!busy) exportMenu?.setEnabled(true);
  builder = mountBuilder(host, {
    dashboard: dashboard!.name,
    sheets: () => dashboard?.worksheets.map((w) => w.name) ?? [],
    titleOf: (sheet) => (template ? sheetTitle(template, sheet) : sheet),
    reportName: () => reportName ?? dashboard?.name ?? '',
    page: () => ({
      pageSize: (document.getElementById('page-size') as HTMLSelectElement).value as PageSize,
      orientation: (document.getElementById('orientation') as HTMLSelectElement).value as Orientation,
    }),
    setPage: (pageSize, orientation) => {
      (document.getElementById('page-size') as HTMLSelectElement).value = pageSize;
      (document.getElementById('orientation') as HTMLSelectElement).value = orientation;
      updateReportLine();
    },
    thumbnail: async (key) => {
      const shot = key === 'dashboard' ? await dashboardShot() : await captureSheet(key);
      return shot ? `data:image/png;base64,${shot.base64}` : undefined;
    },
    defaultShow,
    content: blockContent,
    context: () => buildContext([], [], tableau.extensions.environment.tableauVersion),
    explain: explainBlock,
    visual: visualOf,
    suggest: async (block) => {
      if (block.source.kind !== 'sheet') return undefined;
      const sheet = dashboard?.worksheets.find((w) => w.name === (block.source as { sheet: string }).sheet);
      if (!sheet) return undefined;
      const raw = await previewOf(sheet.name);
      const spec = await specOf(sheet);
      return spec ? suggestFromSpec(spec, raw.columns.map((c) => ({ name: c.name, id: c.id, dataType: c.dataType })), raw) : undefined;
    },
    fields: async (blocks) => {
      const raws: SheetData[] = [];
      for (const name of new Set(blocks.flatMap((b) => (b.source.kind === 'sheet' ? [b.source.sheet] : [])))) {
        const raw = await previewOf(name).catch(() => undefined);
        if (raw) raws.push(raw);
      }
      return fieldInfos(raws);
    },
    changed: (next) => {
      if (!currentReport) return;
      currentReport = { ...currentReport, layout: next };
      followLayout(next);
      // kept in memory: saved on export, on Save, or when leaving (asked)
      markDirty();
    },
    options: () => currentReport?.options ?? {},
    fallback: () => ({
      title: template?.title.trim() || dashboard!.name,
      subtitle: template?.subtitle.trim() ?? '',
      footerText: template?.footerText.trim() ?? '',
      coverPage: template?.coverPage ?? false,
      coverNote: template?.coverNote ?? '',
      contents: template?.contents ?? false,
      contentsGroups: template?.contentsGroups ?? true,
      watermark: template?.watermark?.trim() ?? '',
      watermarkSkipFront: false,
      logo: template?.branding.logo ?? '',
      brandColor: template?.branding.color ?? DEFAULT_BRAND_COLOR,
      theme: template?.theme ?? 'classic',
      negatives: template?.negatives ?? 'tableau',
      negativeRed: template?.negativeRed ?? false,
      zeroDash: template?.zeroDash ?? false,
      accountingTotals: template?.accountingTotals ?? false,
      blockBorders: false,
      filters: [],
    }),
    setOptions: (options) => {
      if (!currentReport) return;
      currentReport = { ...currentReport, options };
      markDirty();
    },
    listing: async () => {
      const inv = await inventory();
      const t = reconcile(savedTemplate(), inv).template;
      return {
        filters: inv.filters.map((f) => ({ field: f.field, show: t.filters[f.field]?.show ?? true, label: t.filters[f.field]?.label ?? '', sheets: f.sheets })),
        showAll: t.showUnfilteredFilters,
        parameters: inv.parameters.map((p) => ({ name: p.name, show: t.parameters[p.name]?.show ?? false, label: t.parameters[p.name]?.label ?? '', value: p.value })),
      };
    },
    setListing: async (l) => {
      // the workbook's template, as Configure saves it
      const inv = await inventory();
      const { template: current } = reconcile(savedTemplate(), inv);
      const next: ReportTemplate = {
        ...current,
        filters: { ...current.filters, ...Object.fromEntries(l.filters.map((f) => [f.field, { ...current.filters[f.field], show: f.show, label: f.label }])) },
        showUnfilteredFilters: l.showAll,
        parameters: { ...current.parameters, ...Object.fromEntries(l.parameters.map((p) => [p.name, { ...current.parameters[p.name], show: p.show, label: p.label }])) },
        revision: current.revision + 1,
        savedAt: new Date().toISOString(),
      };
      tableau.extensions.settings.set(TEMPLATE_SETTINGS_KEY, JSON.stringify(next));
      await tableau.extensions.settings.saveAsync();
      await checkTemplate('export', inv);
      log(`Listed filters and parameters saved (template revision ${next.revision}). Save the workbook to keep it`, 'ok');
    },
    save: () => void saveNow(),
    otherNames: async () => (await listReports({ files: false })).reports.filter((r) => r.id !== currentReport?.id).map((r) => r.name),
    saveAs: (name) => saveAsCopy(name),
    rename: (name) => renameOpen(name),
    // "Save & close": saved without asking, then the Saved reports page
    done: () =>
      void (async () => {
        if (dirty && !(await saveNow())) return; // not saved: stay (the bar says why)
        await leaveReport(() => openWindowScreen('saved', currentReport?.id));
      })(),
    schedule: () => void leaveReport(() => openWindowScreen('schedule', currentReport?.id)),
    canSchedule: canSchedule(),
    scheduleOff: SCHEDULE_ONLY_PUBLISHED,
    dashboardZones,
    // read at each redraw: on Desktop it follows whether the helper is running (checkHelper)
    get pictureOff() {
      return pictureOff();
    },
  }, layout);
  checkHelper();
  // the helper started (or stopped) while the builder is open: the card follows when PixelPrint gets focus again
  if (!helperWatch) {
    helperWatch = true;
    window.addEventListener('focus', () => builder && checkHelper());
  }
}

/** The open report has changes that aren't saved yet. */
let dirty = false;
function markDirty(): void {
  dirty = true;
  builder?.saveState('dirty');
}

/**
 * Leaving the report (Done, Schedule, Home): with unsaved changes, ask first: Save, Don't save
 * (the saved version stays), or stay. Then `next`.
 */
async function leaveReport(next: () => void): Promise<void> {
  if (builder && dirty) {
    const choice = await builder.confirmLeave(currentReport?.name ?? 'this report');
    if (choice === 'cancel') return;
    if (choice === 'save') {
      await saveNow();
      if (dirty) return; // not saved: stay (the bar says why)
    } else {
      dirty = false;
      builder.saveState('saved');
    }
  }
  next();
}

/**
 * Saves and kept files still on their way to the store. Save as… and Rename wait for them: one
 * landing after the open report changed would go to the wrong report, or undo the new name.
 */
const storeWork = new Set<Promise<unknown>>();
function tracked<T>(work: Promise<T>): Promise<T> {
  storeWork.add(work);
  void work.catch(() => undefined).finally(() => storeWork.delete(work));
  return work;
}
async function storeSettled(): Promise<void> {
  while (storeWork.size) await Promise.allSettled([...storeWork]);
}
/** Counts the reports opened (and the panel opened without one): a report opened meanwhile is another one. */
let openSeq = 0;

/** Save the open report now (the builder's bar shows how it went). */
function saveNow(): Promise<boolean> {
  return tracked(saveOpenReport());
}
async function saveOpenReport(): Promise<boolean> {
  clearTimeout(saveTimer);
  const report = reportNow();
  if (!report) return false;
  // a report whose first save failed has no id yet: this save creates it
  dirty = false; // a change made while saving marks it again
  builder?.saveState('saving');
  try {
    const saved = (await saveReport(report)).report;
    if (!applySaved(saved, report)) {
      // renamed while saving (this save may have kept the old name): the next save puts it right;
      // saved as another report meanwhile: that one is open now, its bar says how it went
      if (currentReport && currentReport.id === report.id) markDirty();
      return true;
    }
    builder?.saveState(dirty ? 'dirty' : 'saved');
    workbookSaveHint();
    return true;
  } catch (err) {
    log(`Report "${report.name}" not saved: ${errorText(err)}`, 'warn');
    if (!currentReport || currentReport.id !== report.id || currentReport.name !== report.name) return false; // another report is open now
    dirty = true;
    builder?.saveState('error', err instanceof StoreOffline ? err.message : errorText(err));
    return false;
  }
}

/**
 * A save came back: the open report takes the store's dates and files, and keeps its pages,
 * options and name as they are NOW (edits made while saving stay). False when the report that
 * was saved is no longer the one open (Save as… or a rename finished meanwhile): nothing changes.
 */
function applySaved(saved: SavedReport, sent: ReportSetup): boolean {
  if (!currentReport || currentReport.id !== sent.id || currentReport.name !== sent.name) return false;
  currentReport = { ...saved, layout: currentReport.layout ?? sent.layout, options: currentReport.options ?? sent.options };
  return true;
}

/**
 * "Save as…": the report as it is now (unsaved changes included) becomes a new saved report with
 * this name, and the builder goes on with it, like Save As in Word. The report it came from stays
 * as it was last saved. Not copied: its exported files and schedules. Throws NameTaken.
 */
async function saveAsCopy(name: string): Promise<void> {
  if (busy) throw new Error('An export is running: Save as… once it has finished.');
  await storeSettled();
  const now = reportNow();
  if (!now || !currentReport || !dashboard) throw new Error('No report is open.');
  clearTimeout(saveTimer);
  const from = currentReport;
  const seq = openSeq;
  const wasDirty = dirty;
  dirty = false; // a change made while saving marks it again
  let saved: SavedReport;
  try {
    saved = await tracked(duplicateReport({ ...now, dashboard: dashboard.name }, name));
  } catch (err) {
    dirty = wasDirty || dirty;
    throw err;
  }
  if (!currentReport || openSeq !== seq) throw new Error(`Saved as “${saved.name}”, but another report was opened meanwhile: find the copy in Saved reports.`);
  // the copy is the open report now: its pages and options as they are NOW
  currentReport = { ...saved, layout: currentReport.layout ?? saved.layout, options: retitled(currentReport.options, from.name, saved.name) };
  reportName = saved.name;
  builder?.saveState(dirty ? 'dirty' : 'saved');
  updateReportLine();
  log(`"${from.name}" saved as "${saved.name}" (${saved.id}); "${from.name}" stays as it was last saved`, 'ok');
  workbookSaveHint();
}

/**
 * "Rename": the open report gets a new name. Its saved version is renamed in the store (with its
 * schedules); changes not saved yet stay unsaved. A report never saved just takes the name.
 */
async function renameOpen(name: string): Promise<void> {
  if (busy) throw new Error('An export is running: rename the report once it has finished.');
  await storeSettled();
  if (!currentReport) throw new Error('No report is open.');
  const from = currentReport;
  const seq = openSeq;
  const saved = from.id ? await tracked(renameReport(from.id, name)) : undefined;
  if (!currentReport || openSeq !== seq) return; // another report was opened meanwhile (the saved one is renamed)
  const next = saved?.name ?? name.replace(/\s+/g, ' ').trim().slice(0, 120);
  currentReport = {
    ...currentReport,
    name: next,
    options: retitled(currentReport.options, from.name, next),
    ...(saved ? { updatedAt: saved.updatedAt, updatedBy: saved.updatedBy } : {}),
  } as ReportSetup;
  reportName = next;
  updateReportLine();
  if (!from.id) markDirty();
  log(`Report "${from.name}" renamed "${next}"`, 'ok');
  if (saved) workbookSaveHint();
}

/**
 * Hosted, reports are kept in the workbook (store.ts): Tableau holds them until an author saves
 * the workbook (Desktop: File › Save; Cloud: Save / Publish). Said once a session.
 */
let workbookHinted = false;
function workbookSaveHint(): void {
  if (workbookHinted || storeKind() !== 'workbook') return;
  workbookHinted = true;
  const viewing = (() => {
    try {
      return String(tableau.extensions.environment.mode).toLowerCase() === 'viewing';
    } catch {
      return false;
    }
  })();
  toast(
    'info',
    'Report saved',
    viewing
      ? 'Kept in this browser. To share it with everyone who opens the workbook, open the workbook for editing and save it there.'
      : 'Kept in this browser, and in the workbook once you save the workbook in Tableau (File › Save, or Save / Publish on Tableau Cloud): then everyone who opens it sees the report.',
  );
}

/** The export panel without a report (Home → "Open the export panel"). */
function hideBuilder(): void {
  const was = builder;
  builder?.destroy();
  builder = undefined;
  if (was) scheduleRefresh('the builder closed');
  const host = document.getElementById('builder')!;
  host.hidden = true;
  host.replaceChildren();
  document.querySelector<HTMLElement>('main.panel-body')!.hidden = false;
  configureTitle('Configure the report');
  document.getElementById('configure')!.hidden = !isAuthoring();
}

/** How a sheet shows when first placed: as Configure set it up, else its Tableau visual. */
function defaultShow(sheet: string): ShowAs {
  const chart = sheetSetting(sheet)?.chart;
  if (chart && chart.placement !== 'none') return chart.source === 'tableau' ? 'tableau' : 'chart';
  return 'tableau';
}

const specOf = (sheet: Worksheet): Promise<SheetSpec | undefined> => {
  if (!specs.has(sheet.name)) specs.set(sheet.name, readSheetSpec(sheet).catch(() => undefined));
  return specs.get(sheet.name)!;
};

/**
 * A sheet's settings for one way of showing it: its Configure settings (columns, labels, formats,
 * rules, chart) with the chart switched off (table), PixelPrint's (chart) or the Tableau visual's.
 * A sheet without a chart set up gets one suggested from its design.
 */
async function settingFor(sheet: Worksheet, show: ShowAs, raw: SheetData, own?: SheetSetting): Promise<SheetSetting> {
  const base = baseSetting(sheet, raw, own);
  if (show === 'table' || (show === 'tableau' && (await plainTable(sheet, raw)))) return { ...base, chart: undefined };
  const chart = base.chart ?? (await suggestedChart(sheet, raw));
  return { ...base, chart: { ...chart, placement: 'only', source: show === 'tableau' ? 'tableau' : 'pixelprint' } };
}

/** A sheet that is a plain table in Tableau (a list of rows): its Tableau visual is that table (isPlainTable). */
async function plainTable(sheet: Worksheet, raw: SheetData): Promise<boolean> {
  const spec = await specOf(sheet);
  return !!spec && isPlainTable(spec, raw);
}

/** A visual's settings: its own (edited in the builder), else the workbook's (Configure), else defaults. */
function baseSetting(sheet: Worksheet, raw: SheetData, own?: SheetSetting): SheetSetting {
  return remapFields(
    own ??
      sheetSetting(sheet.name) ?? {
        name: sheet.name,
        include: true,
        title: '',
        columns: raw.columns.map((c) => defaultColumn({ name: c.name, id: c.id, dataType: c.dataType })),
      },
    raw,
  );
}

/**
 * A copy of a visual's settings with fields Tableau renamed (a new caption) followed by their
 * field id, so their headings, formats, rules and chart roles stay (Configure's "Fix mapping").
 */
function remapFields(setting: SheetSetting, raw: SheetData): SheetSetting {
  const s = structuredClone(setting);
  const names = new Set(raw.columns.map((c) => c.name));
  const local = (id: string) => id.replace(/^\[[^\]]*\]\./, '');
  const byId = (id?: string) => (id ? raw.columns.find((c) => c.id === id || local(c.id ?? '') === local(id)) : undefined);
  const fix = <T extends { name: string; id?: string }>(f: T | undefined): void => {
    if (!f || names.has(f.name)) return;
    const now = byId(f.id);
    if (now) f.name = now.name;
  };
  s.columns.forEach(fix);
  if (s.chart) [s.chart.x, s.chart.splitBy, s.chart.panelBy, ...s.chart.series].forEach(fix);
  return s;
}

/** A sheet's first rows as the panel last read them (filters and parameters as they are now). */
async function previewOf(name: string): Promise<SheetData> {
  const sheet = dashboard?.worksheets.find((w) => w.name === name);
  if (!sheet) throw new Error(`"${name}" is no longer on this dashboard.`);
  const raw = rawPreviews.get(name) ?? (await readSheetPreview(sheet, CHART_PREVIEW_ROWS));
  rawPreviews.set(name, raw);
  return raw;
}

/** The builder's right panel: a sheet block's settings as they apply now, and the sheet's columns. */
async function visualOf(block: LayoutBlock): Promise<{ setting: SheetSetting; columns: Array<{ name: string; id: string; dataType: string }> } | undefined> {
  if (block.source.kind !== 'sheet') return undefined;
  const sheet = dashboard?.worksheets.find((w) => w.name === (block.source as { sheet: string }).sheet);
  if (!sheet) return undefined;
  const raw = await previewOf(sheet.name);
  const setting = baseSetting(sheet, raw, block.setting);
  if (block.show !== 'table' && !setting.chart) setting.chart = await suggestedChart(sheet, raw);
  return { setting, columns: raw.columns.map((c) => ({ name: c.name, id: c.id, dataType: c.dataType })) };
}

/** A visual's filters: its own, else the report's. */
function filtersFor(block: LayoutBlock): ReportFilter[] {
  return block.filters ?? currentReport?.options?.filters ?? [];
}

/** A chart like the sheet's own (from its design), else dates or the first text column across, the first measure up. */
async function suggestedChart(sheet: Worksheet, raw: SheetData): Promise<NonNullable<SheetSetting['chart']>> {
  const spec = await specOf(sheet);
  const fromSheet = spec ? suggestFromSpec(spec, raw.columns.map((c) => ({ name: c.name, id: c.id, dataType: c.dataType })), raw) : undefined;
  if (fromSheet) return fromSheet.chart;
  const dims = raw.columns.filter((c) => !isNumberType(c.dataType) && c.name !== 'Measure Names');
  const x = dims.find((c) => isDateType(c.dataType)) ?? dims[0];
  const measure = raw.columns.find((c) => c.dataType === 'float') ?? raw.columns.find((c) => isNumberType(c.dataType));
  const onDates = !!x && isDateType(x.dataType);
  return {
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
}

/** What a builder block shows, from the rows last read (the dashboard: Tableau's picture of it). */
async function blockContent(block: LayoutBlock): Promise<BlockContent> {
  if (!dashboard) return { kind: 'error', text: 'Not connected to Tableau.' };
  if (block.source.kind === 'dashboard') {
    const shot = await dashboardShot();
    return shot
      ? { kind: 'image', url: `data:image/png;base64,${shot.base64}` }
      : {
          kind: 'error',
          text: !onDesktop()
            ? "Tableau's exact picture of the dashboard can only be made on Tableau Desktop for now: the exports leave it out here. Use Dashboard layout to rebuild the dashboard from its sheets."
            : "Tableau's exact picture of the dashboard is taken by PixelPrint's helper, a small program that runs on this computer next to Tableau Desktop, and it isn't running. The exports leave this picture out. Remove it and use Dashboard layout (it rebuilds the dashboard from its sheets), or start the helper and reopen the report.",
        };
  }
  if (block.source.kind === 'text') return { kind: 'error', text: '' }; // drawn by the builder itself
  const name = block.source.sheet;
  const sheet = dashboard.worksheets.find((w) => w.name === name);
  if (!sheet) return { kind: 'error', text: `"${name}" is no longer on this dashboard.` };
  const all = await previewOf(name);
  const filters = filtersFor(block);
  let raw = applyReportFilters(all, filters);
  const filtered = filtersOn(all, filters).map((f) => describeFilter(f));
  let setting = await settingFor(sheet, block.show, raw, block.setting);
  // the columns (and colour scales) over every row read, then the first rows shown
  // every row read (groups and totals add up as in the exports); the builder shows what fits
  // a plain table in Tableau shown as its "Tableau visual" is that table (settingFor gives it no chart)
  if (block.show === 'table' || !setting.chart) return { kind: 'table', data: applyColumns(raw, setting), filtered };
  let chart = await sheetChart(sheet, raw, setting);
  if (!isDrawn(chart)) {
    // the rows kept from the panel's last read may be from before the sheet was ready (still
    // loading, a filter action on): read the sheet and its design again, once, before giving up
    specs.delete(name);
    const fresh = await readSheetPreview(sheet, CHART_PREVIEW_ROWS).catch(() => undefined);
    if (fresh) {
      rawPreviews.set(name, fresh);
      raw = applyReportFilters(fresh, filters);
      setting = await settingFor(sheet, block.show, raw, block.setting);
      chart = await sheetChart(sheet, raw, setting);
      if (isDrawn(chart)) log(`"${name}": drawn after reading the sheet again (the rows kept from before didn't hold its fields)`, 'warn');
    }
  }
  if (!chart || !isDrawn(chart)) {
    const problem = chart?.problem ?? 'No chart could be made from this sheet';
    const detail = await fieldsReport(sheet, raw, problem);
    return { kind: 'error', text: `${problem}. Try Table, or set the chart up under "Chart" in the panel on the right.`, detail, filtered };
  }
  return { kind: 'chart', chart, filtered };
}

const isDrawn = (chart: SheetChart | undefined): boolean =>!!chart && (!!chart.model || !!chart.picture || !!chart.table);

/**
 * For a visual that couldn't be drawn: the fields its design uses against the columns Tableau
 * sent. Logged in full (names and field ids, for matching problems); the short form is returned
 * for the builder to show under the problem.
 */
async function fieldsReport(sheet: Worksheet, raw: SheetData, problem: string): Promise<string> {
  const spec = await specOf(sheet);
  const used: SpecField[] = spec ? [...spec.rows, ...spec.columns, ...spec.marks.flatMap((m) => m.encodings.map((e) => e.field))] : [];
  const unique = [...new Map(used.map((f) => [`${f.name}|${f.id}`, f])).values()];
  const missing = unique.filter((f) => !/^Measure (Names|Values)$/.test(f.name) && !matchColumn(raw.columns, f));
  const marks = spec ? spec.marks.map((m) => `${m.type}[${m.encodings.map((e) => `${e.type}:${e.field.name}`).join(', ')}]`).join(' + ') : 'unknown';
  log(
    `"${sheet.name}" not drawn: ${problem}. ` +
      `Read ${raw.rows.length.toLocaleString()} of ${raw.totalRows.toLocaleString()} rows; columns: ${raw.columns.map((c) => `${c.name} {${c.id}} ${c.dataType}`).join('; ') || 'none'}. ` +
      (spec
        ? `Design: rows [${spec.rows.map((f) => `${f.name} {${f.id}} ${f.role}/${f.continuous ? 'cont' : 'disc'}`).join('; ')}], columns [${spec.columns.map((f) => `${f.name} {${f.id}} ${f.role}/${f.continuous ? 'cont' : 'disc'}`).join('; ')}], marks ${marks}; ` +
          `not in the data: ${missing.map((f) => `${f.name} {${f.id}}`).join('; ') || 'none'}`
        : "Tableau didn't return the sheet's design"),
    'warn',
  );
  if (!spec) return `Tableau didn't return this sheet's design. Columns read: ${raw.columns.map((c) => c.name).join(', ') || 'none'}.`;
  return [
    `Rows read: ${raw.rows.length.toLocaleString()} of ${raw.totalRows.toLocaleString()}.`,
    `Columns read: ${raw.columns.map((c) => c.name).join(', ') || 'none'}.`,
    `The sheet uses: ${unique.map((f) => f.name).join(', ') || 'nothing on Rows, Columns or Marks'} (marks: ${spec.marks.map((m) => m.type).join(' + ') || 'none'}).`,
    ...(missing.length ? [`Not in the data: ${missing.map((f) => f.name).join(', ')}.`] : []),
  ].join(' ');
}

/** What the exports make of a block, for the builder's inspector. */
async function explainBlock(block: LayoutBlock): Promise<string> {
  if (block.source.kind === 'dashboard') return "Tableau's picture of the whole dashboard.";
  if (block.source.kind === 'text') return 'Your own words, formatted.';
  const name = block.source.sheet;
  if (block.show === 'table') return "The sheet's rows as a table. Rows that don't fit the box continue on the next pages (Excel gets every row).";
  if (block.show === 'chart') {
    const own = (block.setting ?? sheetSetting(name))?.chart;
    return `PixelPrint's chart${own ? '' : ', suggested from the sheet'}: an editable chart in PowerPoint, Word and Excel. Change it under "Chart" below.`;
  }
  const sheet = dashboard?.worksheets.find((w) => w.name === name);
  const raw = rawPreviews.get(name);
  if (!sheet || !raw) return "The sheet's own Tableau visual.";
  const spec = await specOf(sheet);
  if (spec && isPlainTable(spec, raw)) return 'This sheet is a list of rows in Tableau, so its Tableau visual is that table: its rows go in as a table, continuing on the next pages. Choose Table to style it.';
  return describeTableauVisual(spec, raw.columns.map((c) => ({ name: c.name, id: c.id, dataType: c.dataType })), raw);
}

/** The open report as the panel has it now (ticks and page may have changed since it opened). */
function reportNow(format?: FileFormat): ReportSetup | undefined {
  if (!currentReport || !dashboard) return undefined;
  // with the builder, the report's visuals are its blocks: all of them, even one this dashboard no longer has
  const placed = activeLayout() ? contentsOf(activeLayout()!) : undefined;
  return {
    ...currentReport,
    pageSize: (document.getElementById('page-size') as HTMLSelectElement).value as PageSize,
    orientation: (document.getElementById('orientation') as HTMLSelectElement).value as Orientation,
    sheets: placed?.sheets ?? dashboard.worksheets.filter((w) => includeInReport.get(w.name)).map((w) => w.name),
    dashboardPicture: placed?.dashboardPicture ?? dashboardPicture,
    formats: format ? [...new Set([...(currentReport.formats ?? []), format])] : currentReport.formats,
    ...(activeLayout() ? { layout: activeLayout() } : {}),
  };
}

/** After an export: the file goes into the saved report's folder, and the report keeps its latest settings. */
/** For the recent files: the saved report an export is kept with, so the file can be downloaded again from the list. */
function keptIn(): { reportId?: string; reportName?: string } {
  return currentReport?.id ? { reportId: currentReport.id, reportName: currentReport.name } : {};
}

async function keepWithReport(format: ReportFormat, file: { data: BlobPart; name: string } | undefined): Promise<void> {
  // the dashboard's Export button leaves the saved report as it is (a viewer can't change the workbook anyway)
  if (headless && !builder) return;
  const report = reportNow(format);
  const label = FORMATS[format].label;
  if (!report?.id || !file) {
    builder?.exported(`${label} exported (not kept: the report isn't saved)`);
    return;
  }
  try {
    const data = file.data instanceof Blob || file.data instanceof ArrayBuffer || file.data instanceof Uint8Array ? file.data : new Blob([file.data]);
    await keepFile(report.id, file.name, data);
    dirty = false; // exporting saves the report
    const saved = (await saveReport(report)).report;
    applySaved(saved, report);
    log(`"${file.name}" kept with the saved report "${report.name}"`, 'ok');
    builder?.saveState(dirty ? 'dirty' : 'saved');
    builder?.exported(`${label} exported and kept with "${report.name}"`);
  } catch (err) {
    log(`"${file.name}" not kept with the saved report: ${errorText(err)}`, 'warn');
    builder?.exported(`${label} exported (not kept with the report: ${errorText(err)})`);
  }
}

/** The dashboard as one full-page picture (Tableau's image through the helper), first in the report. */
async function dashboardPage(): Promise<SheetData | undefined> {
  if (!dashboard) return undefined;
  const shot = await dashboardShot(true); // PixelPrint itself left out
  if (!shot) {
    log('Dashboard picture skipped: Tableau\'s image of the dashboard needs PixelPrint\'s helper with Tableau Desktop', 'warn');
    toast('warn', 'Dashboard picture left out', "Tableau's image of the dashboard needs PixelPrint's helper running next to Tableau Desktop.");
    return undefined;
  }
  const title = dashboard.name;
  return {
    sheet: title,
    displayName: title,
    columns: [],
    rows: [],
    totalRows: 0,
    isComplete: true,
    chart: {
      placement: 'only',
      picture: { title, svg: imageSvg(shot), width: shot.width, height: shot.height, png: shot, captured: true, notes: ["Tableau's image of the whole dashboard."] } as NonNullable<SheetChart['picture']>,
    },
  };
}

async function exportReport(format: ReportFormat): Promise<void> {
  if (!dashboard || busy) return;
  const label = FORMATS[format].label;
  // the builder: its visuals in reading order (page by page, top to bottom, left to right), each
  // shown as chosen; else the panel's ticked sheets. (Step 2: the exports follow the page layout.)
  const placed = activeLayout() ? readingOrder(activeLayout()!).map((p) => p.block) : undefined;
  const sheets = placed
    ? placed.flatMap((b) => (b.source.kind === 'sheet' ? dashboard!.worksheets.filter((w) => w.name === (b.source as { sheet: string }).sheet).slice(0, 1) : []))
    : orderedWorksheets().filter((s) => includeInReport.get(s.name));
  const sheetBlocks = placed?.filter((b) => b.source.kind === 'sheet' && dashboard!.worksheets.some((w) => w.name === (b.source as { sheet: string }).sheet));
  const withPicture = (placed ? placed.some((b) => b.source.kind === 'dashboard') : dashboardPicture) && CHART_FORMATS.has(format);
  if (sheets.length === 0 && !withPicture) {
    toast('warn', 'No sheets in the report', 'Tick at least one sheet under "Sheets in the report", then export again.');
    return;
  }
  let produced: { data: BlobPart; name: string } | undefined;
  const deliver = (data: BlobPart, name: string, mime?: string) => {
    downloadViaBlobLink(data, name, mime);
    produced = { data, name };
  };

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
    const [filters, params] = await Promise.all([readFilters(dashboard, true), readParameters(dashboard)]);
    // the report builder: every format but CSV puts each visual where it is on its page
    const layout = activeLayout();
    if (layout && format !== 'csv') {
      // the dashboard's Export button: the zone keeps no rows of its own, so the sheets' columns the
      // report filters are listed against are read now, as the panel's refresh would have read them
      const columns = !IN_WINDOW && headless && !builder ? await filterColumns(layout) : undefined;
      const ctx = buildContext(filters, params.values, tableau.extensions.environment.tableauVersion, columns);
      const plan = planPlaced(layout, pdfOptions(), await readPlaced(layout, progress), ctx);
      const rows = plan.pages.reduce((n, p) => n + p.items.reduce((m, it) => m + (it.kind === 'table' && !it.continued ? (it.grid?.count ?? 0) : 0), 0), 0);
      progress.step(`Building the ${label} file (${plan.pages.length} page${plan.pages.length === 1 ? '' : 's'})…`);
      await new Promise((r) => setTimeout(r, 0));
      const fileName = `${safeFileName(reportName || ctx.title)} ${timestamp()}.${format}`;
      let summary: string;
      if (format === 'pdf') {
        await drawPlacedCharts(plan); // here: the worker has no fonts to measure with
        if (ctx.watermark) ctx.watermarkImage = watermarkPng(ctx.watermark, ctx.brandColor, plan.geometry.width, plan.geometry.height);
        const { blob, pageCount } = await buildPdfOffThread(ctx, [], pdfOptions(), plan);
        const problems = await checkPdf(blob, pageCount);
        problems.forEach((p) => log(`PDF check: ${p.message}`, p.level));
        if (problems.some((p) => p.level === 'error')) throw new Error('PDF failed its quality check, so it was not downloaded');
        deliver(blob, fileName, 'application/pdf');
        summary = `${pageCount} page${pageCount === 1 ? '' : 's'}, ${Math.round(blob.size / 1024)} KB`;
      } else if (format === 'pptx') {
        const { buildPptxPlaced, PPTX_MIME } = await import('./export/pptx');
        const blob = await buildPptxPlaced(ctx, plan);
        deliver(blob, fileName, PPTX_MIME);
        summary = `${plan.pages.length + (ctx.coverPage ? 1 : 0)} slides, ${Math.round(blob.size / 1024)} KB`;
      } else if (format === 'docx') {
        const { buildDocxPlaced, DOCX_MIME } = await import('./export/docx');
        const blob = await buildDocxPlaced(ctx, plan);
        deliver(blob, fileName, DOCX_MIME);
        summary = `${plan.pages.length} page${plan.pages.length === 1 ? '' : 's'} laid out, ${Math.round(blob.size / 1024)} KB`;
      } else {
        const { buildWorkbookPlaced, XLSX_MIME } = await import('./export/xlsx');
        const buffer = await buildWorkbookPlaced(ctx, plan);
        deliver(buffer, fileName, XLSX_MIME);
        const tabs = layout.pages.length;
        summary = `${tabs} page tab${tabs === 1 ? '' : 's'}, ${Math.round(buffer.byteLength / 1024)} KB`;
      }
      const ms = Math.round(performance.now() - started);
      log(`${label} "${fileName}": ${summary}, laid out as in the builder, ${rows.toLocaleString()} rows, ${ms} ms`, 'ok');
      toast('ok', `${label} exported`, `${summary}. Look in your downloads.`);
      addRecentFile({ name: fileName, format, at: new Date().toISOString(), summary, ...(produced ? keptIn() : {}) });
      void tracked(keepWithReport(format, produced));
      setStatus('Ready', 'ok');
      return;
    }
    const data: SheetData[] = [];
    for (const [i, sheet] of sheets.entries()) {
      const title = template ? sheetTitle(template, sheet.name) : sheet.name;
      progress.step(`Reading "${title}" (${i + 1} of ${sheets.length})…`);
      const raw = await readSheetAll(sheet);
      const block = sheetBlocks?.[i];
      let setting = block ? await settingFor(sheet, block.show, raw) : sheetSetting(sheet.name);
      // a plain table in Tableau set up as its "Tableau visual": its rows, not a blank picture (as in the builder)
      if (!block && setting?.chart?.source === 'tableau' && setting.chart.placement !== 'none' && (await plainTable(sheet, raw))) setting = { ...setting, chart: undefined };
      const sheetData = applyColumns(raw, setting);
      if (CHART_FORMATS.has(format)) sheetData.chart = await sheetChart(sheet, raw, setting);
      if (block?.title) sheetData.displayName = block.title;
      else if (template) sheetData.displayName = title;
      if (format === 'xlsx') logColumnFormats(sheetData);
      data.push(sheetData);
    }
    if (withPicture) {
      progress.step('Getting Tableau\'s picture of the dashboard…');
      const page = await dashboardPage();
      if (page) data.unshift(page);
      if (!data.length) throw new Error("the report has only the dashboard picture, and Tableau's image of the dashboard isn't available");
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
      deliver(blob, fileName, zip ? 'application/zip' : 'text/csv');
      summary = zip
        ? `${data.length} CSV files in one ZIP, ${Math.round(blob.size / 1024)} KB`
        : `${rows.toLocaleString()} ${rows === 1 ? 'row' : 'rows'}, ${Math.round(blob.size / 1024)} KB`;
    } else if (format === 'xlsx') {
      const { buildWorkbook, XLSX_MIME } = await import('./export/xlsx');
      const buffer = await buildWorkbook(ctx, data);
      deliver(buffer, fileName, XLSX_MIME);
      // 5c-4: a chart above or below the table has a tab of its own
      const tabCount = data.length + data.filter((d) => d.chart?.model && d.chart.placement !== 'only').length;
      const charts = data.filter((d) => d.chart?.model).length;
      summary = `${tabCount} tab${tabCount === 1 ? '' : 's'}${charts ? `, ${charts} chart${charts === 1 ? '' : 's'}` : ''}, ${Math.round(buffer.byteLength / 1024)} KB`;
    } else if (format === 'docx') {
      // Phase 5e; the Word library loads only when first used
      const { buildDocx, DOCX_MIME } = await import('./export/docx');
      const blob = await buildDocx(ctx, data, pdfOptions());
      deliver(blob, fileName, DOCX_MIME);
      summary = `${Math.round(blob.size / 1024)} KB${ctx.contents ? '. Word asks to update fields when it opens: choose Yes' : ''}`;
    } else if (format === 'pptx') {
      const { buildPptx, PPTX_MIME } = await import('./export/pptx');
      const blob = await buildPptx(ctx, data);
      deliver(blob, fileName, PPTX_MIME);
      summary = `${Math.round(blob.size / 1024)} KB`;
    } else {
      // 5c: charts are drawn here (the worker has no fonts to measure with), at the page's width
      await drawCharts(data, ctx, pdfOptions(), progress);
      // 6c: in a Web Worker, so the panel keeps responding during long PDFs
      const { blob, pageCount, where } = await buildPdfOffThread(ctx, data, pdfOptions());
      const problems = await checkPdf(blob, pageCount);
      problems.forEach((p) => log(`PDF check: ${p.message}`, p.level));
      if (problems.some((p) => p.level === 'error')) throw new Error('PDF failed its quality check, so it was not downloaded');
      deliver(blob, fileName, 'application/pdf');
      summary = `${pageCount} page${pageCount === 1 ? '' : 's'}, ${Math.round(blob.size / 1024)} KB`;
      log(`PDF built in the ${where === 'worker' ? 'background (Web Worker)' : 'page'}`);
    }

    const ms = Math.round(performance.now() - started);
    log(`${label} "${fileName}": ${summary}, ${rows.toLocaleString()} rows, ${ms} ms`, 'ok');
    toast('ok', `${label} exported`, `${summary}. Look in your downloads.`);
    addRecentFile({ name: fileName, format, at: new Date().toISOString(), summary: summary.split('. ')[0], ...(produced ? keptIn() : {}) });
    void tracked(keepWithReport(format, produced));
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

/**
 * The watermark as a see-through PNG the size of the page (2 px per point): diagonal, bold, in
 * the brand colour. The PDF lays it on top of each page, so tables and charts don't hide it.
 */
function watermarkPng(text: string, color: string, widthPt: number, heightPt: number): string {
  const k = 2;
  const canvas = Object.assign(document.createElement('canvas'), { width: Math.round(widthPt * k), height: Math.round(heightPt * k) });
  const g = canvas.getContext('2d')!;
  const angle = -Math.atan2(heightPt, widthPt) * 0.75;
  g.translate(canvas.width / 2, canvas.height / 2);
  g.rotate(angle);
  g.globalAlpha = 0.08;
  g.fillStyle = color;
  g.textAlign = 'center';
  g.textBaseline = 'middle';
  let size = 200 * k;
  g.font = `700 ${size}px 'Segoe UI', Roboto, Arial, sans-serif`;
  const room = Math.hypot(widthPt, heightPt) * k * 0.7;
  const w = g.measureText(text).width;
  if (w > room) size = Math.floor((size * room) / w);
  g.font = `700 ${size}px 'Segoe UI', Roboto, Arial, sans-serif`;
  g.fillText(text, 0, 0);
  return canvas.toDataURL('image/png');
}

/** Every builder block's data, read in full for the export: its columns applied and its chart as chosen. */
async function readPlaced(layout: ReportLayout, progress: { step(text: string): void }): Promise<Map<string, PlacedSource>> {
  const out = new Map<string, PlacedSource>();
  const raws = new Map<string, SheetData>(); // a sheet placed twice is read once
  const blocks = placedBlocks(layout);
  for (const [i, block] of blocks.entries()) {
    if (block.source.kind === 'dashboard') {
      progress.step("Getting Tableau's picture of the dashboard…");
      const page = await dashboardPage();
      out.set(block.id, { title: block.title?.trim() || dashboard!.name, data: page, problem: page ? undefined : "Tableau's picture of the dashboard needs PixelPrint's helper running next to Tableau Desktop." });
      continue;
    }
    if (block.source.kind === 'text') continue; // its words travel in the layout
    const name = block.source.sheet;
    const title = block.title?.trim() || (template ? sheetTitle(template, name) : name);
    const sheet = dashboard?.worksheets.find((w) => w.name === name);
    if (!sheet) {
      out.set(block.id, { title, data: undefined, problem: `"${name}" is no longer on this dashboard.` });
      continue;
    }
    progress.step(`Reading "${title}" (${i + 1} of ${blocks.length})…`);
    const all = raws.get(name) ?? (await readSheetAll(sheet));
    raws.set(name, all);
    const raw = applyReportFilters(all, filtersFor(block));
    const setting = await settingFor(sheet, block.show, raw, block.setting);
    const data = applyColumns(raw, setting);
    if (block.show !== 'table' && setting.chart) {
      data.chart = await sheetChart(sheet, raw, setting);
      // the export prints the rows instead: say why, with what was read (for a matching problem)
      if (!isDrawn(data.chart)) await fieldsReport(sheet, raw, data.chart?.problem ?? 'No chart could be made from this sheet');
    }
    data.displayName = title;
    out.set(block.id, { title, data });
  }
  return out;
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

function buildContext(filters: AppliedFilter[], params: ParameterValue[], tableauVersion: string, columns = rawPreviews): ReportContext {
  // a report open in the builder has its own title, cover, contents, footer and watermark
  const o = activeLayout() ? currentReport?.options : undefined;
  const own = (v: string | undefined) => (v !== undefined ? v.trim() : undefined);
  return {
    dashboard: dashboard!.name,
    title: own(o?.title) || template?.title.trim() || dashboard!.name,
    subtitle: own(o?.subtitle) ?? template?.subtitle.trim() ?? '',
    footerText: own(o?.footerText) ?? template?.footerText.trim() ?? '',
    templateRevision: template?.revision ?? 0,
    brandColor: o?.brandColor || template?.branding.color || DEFAULT_BRAND_COLOR,
    logo: o?.logo ?? template?.branding.logo ?? '',
    negatives: o?.negatives ?? template?.negatives ?? 'tableau',
    negativeRed: o?.negativeRed ?? template?.negativeRed ?? false,
    coverPage: o?.coverPage ?? template?.coverPage ?? false,
    coverNote: o?.coverNote ?? template?.coverNote ?? '',
    contents: o?.contents ?? template?.contents ?? false,
    contentsGroups: o?.contentsGroups ?? template?.contentsGroups ?? true,
    watermark: own(o?.watermark) ?? template?.watermark?.trim() ?? '',
    watermarkSkipFront: o?.watermarkSkipFront ?? false,
    theme: o?.theme ?? template?.theme ?? 'classic',
    zeroDash: o?.zeroDash ?? template?.zeroDash ?? false,
    accountingTotals: o?.accountingTotals ?? template?.accountingTotals ?? false,
    blockBorders: o?.blockBorders ?? false,
    generatedAt: new Date(),
    timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
    filters: [...(template ? templateFilters(template, filters) : filters), ...(activeLayout() ? builderFilters(columns) : [])],
    parameters: template ? templateParameters(template, params) : params,
    tableauVersion,
  };
}

/** The builder's filters as the report lists them, on the sheets they narrow (`columns`: each sheet's rows as last read). */
function builderFilters(columns: Map<string, SheetData>): AppliedFilter[] {
  const out = new Map<string, AppliedFilter>();
  for (const { block } of activeLayout() ? readingOrder(activeLayout()!) : []) {
    if (block.source.kind !== 'sheet') continue;
    const sheet = block.source.sheet;
    const raw = columns.get(sheet);
    for (const f of raw ? filtersOn(raw, filtersFor(block)) : filtersFor(block)) {
      const text = describeFilter(f);
      const at = text.indexOf(': ');
      const had = out.get(text);
      if (had) {
        if (!had.sheets.includes(sheet)) had.sheets.push(sheet);
      } else out.set(text, { field: text.slice(0, at), fieldId: `pixelprint:${f.field}`, kind: 'report', description: `${text.slice(at + 2)} (report filter)`, isAll: false, sheets: [sheet] });
    }
  }
  return [...out.values()];
}

/**
 * For the Export button's report: each filtered sheet's preview, read as the panel's refresh reads it
 * (its rows, its row count), for builderFilters. Only for this export: the columns change with the
 * filters and parameters. A sheet that can't be read has none, and its filters are listed as they are.
 */
async function filterColumns(layout: ReportLayout): Promise<Map<string, SheetData>> {
  const reads = new Map<string, Promise<SheetData | undefined>>(); // a sheet placed twice is read once
  for (const { block } of readingOrder(layout)) {
    if (block.source.kind !== 'sheet' || !filtersFor(block).length) continue;
    const name = block.source.sheet;
    const sheet = dashboard?.worksheets.find((w) => w.name === name);
    if (!sheet || reads.has(name)) continue;
    reads.set(name, readSheetPreview(sheet, wantsChart(sheetSetting(name)) ? CHART_PREVIEW_ROWS : PREVIEW_ROWS).catch(() => undefined));
  }
  const out = new Map<string, SheetData>();
  for (const [name, read] of reads) {
    const raw = await read;
    if (raw) out.set(name, raw);
  }
  return out;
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

async function readInventory(db: Dashboard, together = false): Promise<Inventory> {
  const [filters, params] = await Promise.all([readFilters(db, together), readParameters(db)]);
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
async function checkTemplate(when: 'load' | 'export', known?: Inventory): Promise<CompatReport> {
  const { template: reconciled, report } = reconcile(savedTemplate(), known ?? (await readInventory(dashboard!, when === 'export')));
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
    // a report open in the builder: its pages, branding and visuals' settings are edited there
    ...(builder ? { only: ['fields' as const] } : {}),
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
// whatever happens (no Tableau, an error), the loading screen goes
void start().finally(booted);
