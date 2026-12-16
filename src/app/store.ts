// Saved reports and schedules. In development, kept in the project folder by PixelPrint's local
// helper (helper/store.mjs): saved-reports/<id>/report.json + every file exported from the
// report, and saved-reports/schedules.json (a web page can't write files, so the helper does it).
// Hosted, kept in the Tableau workbook and this browser: see "Where reports live" below.

import type { ReportFilter } from '../report/reportFilters';
import type { NegativeStyle, SheetSetting } from '../report/template';
import type { ReportThemeId } from '../report/theme';

const HELPER = 'http://localhost:4179';

export type PageSize = 'A4' | 'LETTER' | 'LEGAL';
export type Orientation = 'auto' | 'portrait' | 'landscape';
export type FileFormat = 'pdf' | 'pptx' | 'xlsx' | 'docx' | 'csv';

/** How a visual shows in the report: its data as a table, PixelPrint's chart, or the sheet's Tableau visual. */
export type ShowAs = 'table' | 'chart' | 'tableau';

/**
 * A visual placed on a report page, on a snap grid over the page's usable area (inside the
 * margins): 12 columns across, 24 rows down. The same layout converts to every export format.
 */
/** A text box's words: paragraphs of runs with simple formatting, one size for the box. */
export interface TextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string; // #RRGGBB
}
export interface TextParagraph {
  runs: TextRun[];
  align?: 'left' | 'center' | 'right';
  bullet?: boolean;
}
export interface TextContent {
  paragraphs: TextParagraph[];
  size: number; // points
}

export interface LayoutBlock {
  id: string;
  source: { kind: 'sheet'; sheet: string } | { kind: 'dashboard' } | { kind: 'text' };
  /** a text box's words (source kind 'text') */
  text?: TextContent;
  show: ShowAs; // the dashboard is always its picture
  col: number; // 0…11
  span: number; // 1…12
  row: number; // 0…23
  rows: number; // 1…24
  title?: string; // the block's heading; empty: the sheet's report title
  /**
   * The visual's own settings (columns, labels, formats, totals, rules, colour scales, chart),
   * edited in the builder's right panel. Absent: the workbook's (Configure), else defaults.
   */
  setting?: SheetSetting;
  /** the visual's own filters, in place of the report's (absent: the report's filters) */
  filters?: ReportFilter[];
}

export interface LayoutPage {
  id: string;
  blocks: LayoutBlock[];
  /**
   * A page a long table continues on, with the person's own visuals beside it: the `part`-th
   * page after the table's own (1 = the first one). `col`/`span`: the table's column, kept free.
   * Absent: an ordinary page.
   */
  continues?: { block: string; part: number; col: number; span: number };
}

export interface ReportLayout {
  pages: LayoutPage[];
}

/**
 * A report's own "Report and pages" settings, edited in the builder (empty: the workbook's,
 * from Configure). Saved with the report, so each report has its own cover, footer …
 */
export interface ReportOptions {
  title?: string;
  subtitle?: string;
  footerText?: string;
  coverPage?: boolean;
  coverNote?: string;
  contents?: boolean;
  /** the contents also lists each group of a grouped table, under it */
  contentsGroups?: boolean;
  watermark?: string;
  /** the watermark leaves out the cover and contents pages */
  watermarkSkipFront?: boolean;
  /** branding: the logo (JPEG data URL, '' = PixelPrint's mark), the brand colour, the tables' look */
  logo?: string;
  brandColor?: string;
  theme?: ReportThemeId;
  /** numbers: how negatives are written, negatives in red, zero as "–", double rule under the total */
  negatives?: NegativeStyle;
  negativeRed?: boolean;
  zeroDash?: boolean;
  accountingTotals?: boolean;
  /** a light line with rounded corners around each visual on the builder's pages */
  blockBorders?: boolean;
  /** the report's filters: every visual that has the field keeps only the rows they keep */
  filters?: ReportFilter[];
}

export const GRID_COLS = 12;
export const GRID_ROWS = 24;

/** What a report is made of: its name, page, and the dashboard's visuals in it. */
export interface ReportSetup {
  id?: string; // set once saved
  name: string;
  dashboard: string;
  pageSize: PageSize;
  orientation: Orientation;
  sheets: string[]; // worksheet names, in the dashboard's order
  dashboardPicture: boolean; // the whole dashboard as a full-page picture, first
  formats?: FileFormat[]; // formats exported so far
  /** the report builder's pages; sheets / dashboardPicture follow from it (older reports have none) */
  layout?: ReportLayout;
  /** the report's own title, cover, contents, footer and watermark */
  options?: ReportOptions;
}

export interface SavedFile {
  name: string;
  size: number;
  savedAt: string;
}

export interface SavedReport extends ReportSetup {
  id: string;
  createdBy: string;
  createdAt: string;
  updatedBy: string;
  updatedAt: string;
  files: SavedFile[];
}

export type Frequency = 'daily' | 'weekly' | 'monthly';

export interface Schedule {
  id?: string;
  reportId?: string;
  name: string; // the report's name
  dashboard: string;
  formats: FileFormat[];
  recipients: string[];
  frequency: Frequency;
  day: string; // weekly: Monday…; monthly: 1…28
  time: string; // HH:MM, 24 h
  timeZone: string;
  startDate: string; // YYYY-MM-DD
  endDate?: string;
  subject: string;
  message: string;
  status: 'draft' | 'active' | 'paused';
  createdBy?: string;
  createdAt?: string;
  updatedAt?: string;
}

/** The helper isn't running (or refused): the screens say how to start it. */
export class StoreOffline extends Error {}

/** A report with this name exists already (names are compared ignoring case and extra spaces). */
export class NameTaken extends Error {}

/** A report name as compared: one space between words, lower case. */
export const sameName = (name: string): string => name.replace(/\s+/g, ' ').trim().toLowerCase();

function user(): string {
  try {
    return sessionStorage.getItem('pixelprint.signedIn') ?? '';
  } catch {
    return '';
  }
}

async function call<T>(path: string, init: { method?: string; json?: unknown; body?: BodyInit; timeout?: number; raw?: boolean } = {}): Promise<T> {
  let response: Response;
  try {
    response = await fetch(`${HELPER}${path}`, {
      method: init.method ?? (init.json !== undefined ? 'POST' : 'GET'),
      headers: {
        'X-PixelPrint-Request': '1',
        'X-PixelPrint-User': user(),
        ...(init.json !== undefined ? { 'Content-Type': 'application/json' } : {}),
      },
      body: init.json !== undefined ? JSON.stringify(init.json) : init.body,
      signal: AbortSignal.timeout(init.timeout ?? 15_000),
    });
  } catch {
    throw new StoreOffline("PixelPrint's helper isn't running, so reports can't be saved or opened. Start PixelPrint with npm run dev.");
  }
  if (init.raw && response.ok) return response as T;
  const body = (await response.json().catch(() => ({}))) as T & { error?: string };
  if (response.status === 409) throw new NameTaken(body.error ?? 'A report with this name exists already.');
  if (!response.ok) throw new Error(body.error ?? `The helper answered ${response.status}`);
  return body;
}

// Where reports live. On the developer's machine (the page served from localhost by `npm run dev`)
// the helper keeps them in the project folder. Hosted (GitHub Pages, AWS: Tableau Cloud, or Tableau
// Desktop loading the hosted URL) there is no helper: report designs and schedules are kept IN
// THE WORKBOOK (the extension's settings, saved with it: shared with everyone who opens it, kept
// once an author saves or publishes the workbook), and the files exported from a report in this
// browser (IndexedDB: per person and browser).
const ON_HELPER = typeof location !== 'undefined' && /^(localhost|127\.0\.0\.1)$/.test(location.hostname);
/** 'workbook' when reports are kept in the Tableau workbook (hosted), 'folder' on the helper. */
export const storeKind = (): 'folder' | 'workbook' => (ON_HELPER ? 'folder' : 'workbook');

/**
 * The saved reports, newest first. `{ files: false }`: for a list of names, without looking up the
 * files this browser keeps for each report (one lookup per report, and they pile up with every export).
 */
export async function listReports({ files = true }: { files?: boolean } = {}): Promise<{ reports: SavedReport[]; folder: string }> {
  if (ON_HELPER) return call('/api/reports');
  const reports = await readList<SavedReport>(REPORTS_KEY);
  if (!files) return { reports: [...reports].sort(newestFirst).map((r) => ({ ...r, files: [] })), folder: WORKBOOK };
  return { reports: await withFiles(reports), folder: WORKBOOK };
}
export const getReport = async (id: string): Promise<SavedReport> => (ON_HELPER ? call(`/api/reports/${encodeURIComponent(id)}`) : workbookReport(id));
export const saveReport = async (r: ReportSetup): Promise<{ report: SavedReport; folder: string }> => (ON_HELPER ? call('/api/reports', { json: r }) : saveInWorkbook(r));
export async function deleteReport(id: string): Promise<{ ok: true }> {
  if (ON_HELPER) return call(`/api/reports/${encodeURIComponent(id)}`, { method: 'DELETE' });
  await writeList(REPORTS_KEY, (await readList<SavedReport>(REPORTS_KEY)).filter((r) => r.id !== id), id);
  await dropFiles(id).catch(() => undefined);
  return { ok: true };
}

/** Keep an exported file in the saved report's folder (hosted: in this browser). */
export function keepFile(id: string, name: string, data: Blob | ArrayBuffer | Uint8Array): Promise<{ name: string; path: string }> {
  const body = data instanceof Blob ? data : new Blob([data as BlobPart]);
  if (!ON_HELPER) return putFile(id, name, body).then(() => ({ name, path: 'this browser' }));
  return call(`/api/reports/${encodeURIComponent(id)}/files/${encodeURIComponent(name)}`, { method: 'PUT', body, timeout: 120_000 });
}

/** A file kept with a saved report, to download again. */
export async function fetchFile(id: string, name: string): Promise<Blob> {
  if (!ON_HELPER) return getFile(id, name);
  const response = await call<Response>(`/api/reports/${encodeURIComponent(id)}/files/${encodeURIComponent(name)}`, { raw: true, timeout: 120_000 });
  return response.blob();
}

// ---------------------------------------------------------------- copies and renames

/**
 * The report's options for its new name: a title that is still the old name (as Create report
 * sets it) follows the name; a title of the person's own stays.
 */
export function retitled(options: ReportOptions | undefined, oldName: string, newName: string): ReportOptions | undefined {
  if (!options || options.title === undefined || sameName(options.title) !== sameName(oldName)) return options;
  return { ...options, title: newName };
}

/** "Sales (copy)", else "Sales (copy 2)" … : the first name no other report has. */
export function copyName(name: string, taken: Iterable<string>): string {
  const used = new Set([...taken].map(sameName));
  const base = name.replace(/\s+\(copy(?: \d+)?\)$/i, '').trim() || 'Report';
  for (let i = 1; i < 100_000; i++) {
    // the base is shortened to make room for the suffix: names stay within 120 characters
    const suffix = ` (copy${i === 1 ? '' : ` ${i}`})`;
    const next = `${base.slice(0, 120 - suffix.length).trimEnd()}${suffix}`;
    if (!used.has(sameName(next))) return next;
  }
  return `${base.slice(0, 100).trimEnd()} (copy ${Date.now().toString(36)})`;
}

/**
 * A new report with this name and everything else of `report` (pages, visuals, filters, options).
 * Not its exported files or schedules: those stay with the report they were made from.
 */
export function copyOf(report: ReportSetup, name: string): ReportSetup {
  return {
    name,
    dashboard: report.dashboard,
    pageSize: report.pageSize,
    orientation: report.orientation,
    sheets: [...report.sheets],
    dashboardPicture: report.dashboardPicture,
    formats: [],
    ...(report.layout ? { layout: structuredClone(report.layout) } : {}),
    ...(report.options ? { options: retitled(structuredClone(report.options), report.name, name) } : {}),
  };
}

/** Duplicate a saved report under a new name (NameTaken when another report has it). */
export const duplicateReport = async (report: ReportSetup, name: string): Promise<SavedReport> => (await saveReport(copyOf(report, name))).report;

/**
 * Give a saved report a new name: its saved version (not edits still open in the builder) gets
 * the name, a title that was the old name follows it, and its schedules say the new name.
 */
export async function renameReport(id: string, name: string): Promise<SavedReport> {
  const saved = await getReport(id);
  const { files: _files, ...setup } = saved;
  const report = (await saveReport({ ...setup, name, options: retitled(setup.options, saved.name, name) })).report;
  try {
    const { schedules } = await listSchedules();
    const renamed = schedules
      .filter((x) => x.reportId === id && x.name !== report.name)
      .map((s) => ({ ...s, name: report.name, subject: s.subject === `${s.name} - Auto Delivery` ? `${report.name} - Auto Delivery` : s.subject }));
    if (ON_HELPER) for (const s of renamed) await saveSchedule(s);
    else if (renamed.length) {
      // in the workbook: every schedule saved as saveSchedule saves it, one after another, then the list
      // written once (each write sends the workbook's whole settings to Tableau)
      let list = schedules;
      for (const s of renamed) list = withSchedule(list, s).list;
      await writeList(SCHEDULES_KEY, list);
    }
  } catch (err) {
    console.warn(`[PixelPrint] schedules of "${report.name}" still show its old name: ${err instanceof Error ? err.message : String(err)}`);
  }
  return report;
}

export const listSchedules = async (): Promise<{ schedules: Schedule[] }> => (ON_HELPER ? call('/api/schedules') : { schedules: await readList<Schedule>(SCHEDULES_KEY) });
export const saveSchedule = async (s: Schedule): Promise<{ schedule: Schedule }> => (ON_HELPER ? call('/api/schedules', { json: s }) : scheduleInWorkbook(s));
export async function deleteSchedule(id: string): Promise<{ ok: true }> {
  if (ON_HELPER) return call(`/api/schedules/${encodeURIComponent(id)}`, { method: 'DELETE' });
  await writeList(SCHEDULES_KEY, (await readList<Schedule>(SCHEDULES_KEY)).filter((s) => s.id !== id), id);
  return { ok: true };
}

// ---------------------------------------------------------------- in the workbook (hosted)

const REPORTS_KEY = 'pixelprint.reports';
const SCHEDULES_KEY = 'pixelprint.schedules';
const WORKBOOK = 'this workbook';
/** Kept well under what a workbook's extension settings should hold (logos are the big part). */
const MAX_SETTINGS_CHARS = 1_500_000;

function settings() {
  const s = typeof tableau !== 'undefined' ? tableau.extensions?.settings : undefined;
  if (!s) throw new StoreOffline("PixelPrint isn't connected to Tableau here, so reports can't be saved or opened.");
  return s;
}

/**
 * Tableau keeps the settings only once the workbook itself is saved (an author: File › Save, or
 * Save / Publish on Tableau Cloud). Reload the page before that, or work on a dashboard you can
 * only view, and they're gone: the reports vanished from Saved reports after a refresh. So every
 * list is also kept in this browser, and a list is the two merged (the newer copy of a report
 * wins; one deleted in this browser stays deleted). The browser's copy is per dashboard.
 */
type Dated = { id?: string; updatedAt?: string };

function workbookList<T>(key: string): T[] {
  const text = settings().get(key);
  if (!text) return [];
  try {
    const list = JSON.parse(text) as unknown;
    return Array.isArray(list) ? (list as T[]) : [];
  } catch {
    return [];
  }
}

/** The dashboard the browser's copy belongs to (one PixelPrint origin serves every workbook). */
function scope(key: string): string {
  let board = '';
  try {
    board = tableau.extensions.dashboardContent?.dashboard?.name ?? '';
  } catch {
    // a dialog without the dashboard: one list for all
  }
  return `${key}|${board}`;
}

async function readList<T extends Dated>(key: string): Promise<T[]> {
  const inWorkbook = workbookList<T>(key);
  const kept = await browserList<T>(scope(key)).catch(() => undefined);
  if (!kept) return inWorkbook;
  const deleted = new Set(kept.deleted);
  const byId = new Map<string, T>();
  for (const item of [...inWorkbook, ...kept.list]) {
    if (!item.id || deleted.has(item.id)) continue;
    const had = byId.get(item.id);
    if (!had || (item.updatedAt ?? '') > (had.updatedAt ?? '')) byId.set(item.id, item);
  }
  return [...byId.values()];
}

/** Every write: this browser first (always kept), then the workbook (kept once the workbook is saved). */
async function writeList(key: string, list: unknown[], deletedId?: string): Promise<void> {
  const kept = await browserList(scope(key)).catch(() => undefined);
  const deleted = [...new Set([...(kept?.deleted ?? []), ...(deletedId ? [deletedId] : [])])].slice(-500);
  const inBrowser = await putBrowserList(scope(key), list, deleted).then(
    () => true,
    () => false,
  );
  const text = JSON.stringify(list);
  const others = key === REPORTS_KEY ? (settings().get(SCHEDULES_KEY) ?? '') : (settings().get(REPORTS_KEY) ?? '');
  if (text.length + others.length > MAX_SETTINGS_CHARS) {
    if (inBrowser) return void console.warn('[PixelPrint] too much for the workbook: kept in this browser only');
    throw new Error('Too much to keep in the workbook: delete reports you no longer need, or use a smaller logo.');
  }
  const s = settings();
  s.set(key, text);
  try {
    await s.saveAsync();
  } catch (err) {
    if (inBrowser) return void console.warn(`[PixelPrint] the workbook didn't take it (kept in this browser): ${err instanceof Error ? err.message : String(err)}`);
    throw new Error(`Tableau didn't keep it in the workbook (${err instanceof Error ? err.message : String(err)}). Saving reports needs the workbook open for editing.`);
  }
}

const randomHex = (bytes: number) => [...crypto.getRandomValues(new Uint8Array(bytes))].map((b) => b.toString(16).padStart(2, '0')).join('');
/** An id from a report name, as the helper makes them: "Sales_pixel_perfect" → "sales-pixel-perfect-4f2a". */
const newId = (name: string) =>
  `${name.toLowerCase().normalize('NFKD').replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 50) || 'report'}-${randomHex(2)}`;

async function workbookReport(id: string): Promise<SavedReport> {
  const r = (await readList<SavedReport>(REPORTS_KEY)).find((x) => x.id === id);
  if (!r) throw new Error('No such saved report.');
  return (await withFiles([r]))[0];
}

async function saveInWorkbook(body: ReportSetup): Promise<{ report: SavedReport; folder: string }> {
  const name = body.name.trim().slice(0, 120);
  if (!name) throw new Error('A saved report needs a name.');
  const all = await readList<SavedReport>(REPORTS_KEY);
  const id = body.id && /^[a-z0-9-]{1,80}$/.test(body.id) ? body.id : newId(name);
  const clash = all.find((r) => r.id !== id && sameName(r.name) === sameName(name));
  if (clash) throw new NameTaken(`A report called "${clash.name}" already exists. Choose another name.`);
  const old = all.find((r) => r.id === id);
  const now = new Date().toISOString();
  const who = user() || 'unknown';
  const { files: _files, ...rest } = body as ReportSetup & { files?: unknown };
  const meta: SavedReport = {
    ...rest,
    id,
    name,
    formats: body.formats ?? old?.formats ?? [],
    ...(body.layout ? { layout: body.layout } : old?.layout ? { layout: old.layout } : {}),
    ...(body.options ? { options: body.options } : old?.options ? { options: old.options } : {}),
    createdBy: old?.createdBy ?? who,
    createdAt: old?.createdAt ?? now,
    updatedBy: who,
    updatedAt: now,
    files: [],
  };
  const { files: _none, ...stored } = meta;
  await writeList(REPORTS_KEY, [stored, ...all.filter((r) => r.id !== id)]);
  return { report: (await withFiles([meta]))[0], folder: WORKBOOK };
}

async function scheduleInWorkbook(body: Schedule): Promise<{ schedule: Schedule }> {
  const { list, next } = withSchedule(await readList<Schedule>(SCHEDULES_KEY), body);
  await writeList(SCHEDULES_KEY, list);
  return { schedule: next };
}

/** The schedules list with one schedule saved in it (new, or in place of the one with its id), at the end. */
function withSchedule(all: Schedule[], body: Schedule): { list: Schedule[]; next: Schedule } {
  if (!body.name?.trim()) throw new Error('A schedule needs a report.');
  const id = body.id && /^[a-z0-9-]{1,80}$/.test(body.id) ? body.id : `sched-${randomHex(4)}`;
  const old = all.find((s) => s.id === id);
  const now = new Date().toISOString();
  const next: Schedule = { ...old, ...body, id, createdBy: old?.createdBy ?? (user() || 'unknown'), createdAt: old?.createdAt ?? now, updatedAt: now };
  return { list: [...all.filter((s) => s.id !== id), next], next };
}

// ---------------------------------------------------------------- exported files, in this browser

const DB_NAME = 'pixelprint';
const FILES = 'files';
const LISTS = 'lists'; // the browser's copy of the reports and schedules lists
type StoredFile = { key: string; report: string; name: string; blob: Blob; size: number; savedAt: string };
type StoredList = { key: string; list: unknown[]; deleted: string[] };

let dbOpen: Promise<IDBDatabase> | undefined;
function filesDb(): Promise<IDBDatabase> {
  dbOpen ??= new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 2);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(FILES)) db.createObjectStore(FILES, { keyPath: 'key' }).createIndex('report', 'report');
      if (!db.objectStoreNames.contains(LISTS)) db.createObjectStore(LISTS, { keyPath: 'key' });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error ?? new Error("This browser can't keep files."));
  });
  dbOpen.catch(() => (dbOpen = undefined));
  return dbOpen;
}

async function browserList<T>(key: string): Promise<{ list: T[]; deleted: string[] }> {
  const rec = (await inStore('readonly', (s) => s.get(key), LISTS)) as StoredList | undefined;
  return { list: (rec?.list ?? []) as T[], deleted: rec?.deleted ?? [] };
}

const putBrowserList = (key: string, list: unknown[], deleted: string[]) => inStore('readwrite', (s) => s.put({ key, list, deleted } satisfies StoredList), LISTS);

function inStore<T>(mode: IDBTransactionMode, work: (store: IDBObjectStore) => IDBRequest<T>, storeName = FILES): Promise<T> {
  return filesDb().then(
    (db) =>
      new Promise<T>((resolve, reject) => {
        const tx = db.transaction(storeName, mode);
        const req = work(tx.objectStore(storeName));
        tx.oncomplete = () => resolve(req.result);
        tx.onerror = () => reject(tx.error ?? req.error ?? new Error('The browser refused.'));
        tx.onabort = () => reject(tx.error ?? new Error('The browser refused (is it out of space?).'));
      }),
  );
}

const putFile = (report: string, name: string, blob: Blob) =>
  inStore('readwrite', (s) => s.put({ key: `${report}/${name}`, report, name, blob, size: blob.size, savedAt: new Date().toISOString() } satisfies StoredFile));

async function getFile(report: string, name: string): Promise<Blob> {
  const f = (await inStore('readonly', (s) => s.get(`${report}/${name}`))) as StoredFile | undefined;
  if (!f) throw new Error('That file was kept in another browser (exported files stay in the browser they were made in).');
  return f.blob;
}

/** A report's kept files as listed, newest first. */
const savedFiles = (all: StoredFile[]): SavedFile[] => all.map((f) => ({ name: f.name, size: f.size, savedAt: f.savedAt })).sort((a, b) => b.savedAt.localeCompare(a.savedAt));

/** Every file kept for a report, deleted in one go (one transaction, not one per file). */
function dropFiles(report: string): Promise<void> {
  return inStore('readwrite', (s) => {
    const keys = s.index('report').getAllKeys(report);
    // asked while the transaction is still open, so the deletes go in it
    keys.onsuccess = () => keys.result.forEach((k) => s.delete(k));
    return keys;
  }).then(() => undefined);
}

const newestFirst = (a: SavedReport, b: SavedReport) => (b.updatedAt ?? '').localeCompare(a.updatedAt ?? '');

/** The reports with the files this browser keeps for them (none when it can't keep files). */
async function withFiles(reports: SavedReport[]): Promise<SavedReport[]> {
  const sorted = [...reports].sort(newestFirst);
  if (!sorted.length) return [];
  const files = await keptFiles(sorted.map((r) => r.id)).catch(() => sorted.map(() => []));
  return sorted.map((r, i) => ({ ...r, files: files[i] }));
}

/** Each report's kept files, all looked up in one transaction; a report whose lookup fails has none. */
function keptFiles(reports: string[]): Promise<SavedFile[][]> {
  return filesDb().then(
    (db) =>
      new Promise<SavedFile[][]>((resolve, reject) => {
        const out: SavedFile[][] = reports.map(() => []);
        const tx = db.transaction(FILES, 'readonly');
        const index = tx.objectStore(FILES).index('report');
        reports.forEach((report, i) => {
          try {
            const req = index.getAll(report);
            req.onsuccess = () => (out[i] = savedFiles(req.result as StoredFile[]));
            req.onerror = (e) => {
              // this report only: the others are still looked up
              e.preventDefault();
              e.stopPropagation();
            };
          } catch {
            // not a key the browser takes: this report has none
          }
        });
        tx.oncomplete = () => resolve(out);
        tx.onerror = () => reject(tx.error ?? new Error('The browser refused.'));
        tx.onabort = () => reject(tx.error ?? new Error('The browser refused (is it out of space?).'));
      }),
  );
}

/** The next `count` run times of a schedule (UI only: nothing runs them yet). */
export function upcomingRuns(s: Pick<Schedule, 'frequency' | 'day' | 'time' | 'startDate' | 'endDate'>, count = 4, from = new Date()): Date[] {
  const [hh, mm] = (s.time || '09:00').split(':').map(Number);
  const start = s.startDate ? new Date(`${s.startDate}T00:00:00`) : new Date(from);
  const end = s.endDate ? new Date(`${s.endDate}T23:59:59`) : undefined;
  let d = new Date(Math.max(start.getTime(), new Date(from.getFullYear(), from.getMonth(), from.getDate()).getTime()));
  d.setHours(hh || 0, mm || 0, 0, 0);
  const out: Date[] = [];
  const days = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
  for (let guard = 0; out.length < count && guard < 800; guard++) {
    const due =
      s.frequency === 'daily' ||
      (s.frequency === 'weekly' && days[d.getDay()] === (s.day || 'monday').toLowerCase()) ||
      (s.frequency === 'monthly' && d.getDate() === Math.min(28, Number(s.day) || 1));
    if (due && d >= from && d >= start) {
      if (end && d > end) break;
      out.push(new Date(d));
    }
    d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1, hh || 0, mm || 0);
  }
  return out;
}

export const PAGE_SIZES: Record<PageSize, string> = { A4: 'A4', LETTER: 'Letter', LEGAL: 'Legal' };
export const ORIENTATIONS: Record<Orientation, string> = { auto: 'Automatic', portrait: 'Portrait', landscape: 'Landscape' };
