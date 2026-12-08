// Saved reports and schedules, kept in the project folder by PixelPrint's local helper
// (helper/store.mjs): saved-reports/<id>/report.json + every file exported from the report, and
// saved-reports/schedules.json. A web page can't write files, so the helper does it.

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

export const listReports = () => call<{ reports: SavedReport[]; folder: string }>('/api/reports');
export const getReport = (id: string) => call<SavedReport>(`/api/reports/${encodeURIComponent(id)}`);
export const saveReport = (r: ReportSetup) => call<{ report: SavedReport; folder: string }>('/api/reports', { json: r });
export const deleteReport = (id: string) => call<{ ok: true }>(`/api/reports/${encodeURIComponent(id)}`, { method: 'DELETE' });

/** Keep an exported file in the saved report's folder. */
export function keepFile(id: string, name: string, data: Blob | ArrayBuffer | Uint8Array): Promise<{ name: string; path: string }> {
  const body = data instanceof Blob ? data : new Blob([data as BlobPart]);
  return call(`/api/reports/${encodeURIComponent(id)}/files/${encodeURIComponent(name)}`, { method: 'PUT', body, timeout: 120_000 });
}

/** A file kept with a saved report, to download again. */
export async function fetchFile(id: string, name: string): Promise<Blob> {
  const response = await call<Response>(`/api/reports/${encodeURIComponent(id)}/files/${encodeURIComponent(name)}`, { raw: true, timeout: 120_000 });
  return response.blob();
}

export const listSchedules = () => call<{ schedules: Schedule[] }>('/api/schedules');
export const saveSchedule = (s: Schedule) => call<{ schedule: Schedule }>('/api/schedules', { json: s });
export const deleteSchedule = (id: string) => call<{ ok: true }>(`/api/schedules/${encodeURIComponent(id)}`, { method: 'DELETE' });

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
