// Saved reports and schedules, kept in the project folder by the local helper (helper/store.mjs):
// saved-reports/<id>/report.json + the files exported from it, and saved-reports/schedules.json.

import type { ReportTemplate } from '../report/template';
import type { ReportFormat } from '../ui/panelChrome';
import { helperFetch } from './session';

export interface SavedFile {
  name: string;
  size: number;
  savedAt: string;
}

export interface SavedReportSummary {
  id: string;
  name: string;
  dashboard: string;
  formats: ReportFormat[];
  savedBy: string;
  savedAt: string;
  updatedBy: string;
  updatedAt: string;
  files: SavedFile[];
  sheets: number;
}

export interface SavedReport extends Omit<SavedReportSummary, 'files' | 'sheets'> {
  template: ReportTemplate;
}

export type Frequency = 'daily' | 'weekly' | 'monthly';

export interface Schedule {
  id?: string;
  name: string; // the report's name
  reportId?: string; // the saved report it sends
  dashboard: string;
  formats: ReportFormat[];
  recipients: string[];
  allowRecipientEdits: boolean;
  frequency: Frequency;
  day: string; // weekly: Monday…; monthly: 1…28
  time: string; // HH:MM, 24 h
  timeZone: string;
  startDate: string; // YYYY-MM-DD
  endDate?: string;
  subject: string;
  message: string;
  attachFiles: boolean;
  latestData: boolean;
  includeFilters: boolean;
  editableObjects: boolean;
  status: 'draft' | 'active' | 'paused';
  createdBy?: string;
  createdAt?: string;
  updatedAt?: string;
}

export const listReports = () => helperFetch<{ reports: SavedReportSummary[]; folder: string }>('/api/reports');
export const getReport = (id: string) => helperFetch<SavedReport>(`/api/reports/${encodeURIComponent(id)}`);
export const saveReport = (r: { id?: string; name: string; dashboard: string; formats: ReportFormat[]; template: ReportTemplate }) =>
  helperFetch<{ id: string; folder: string }>('/api/reports', { json: r });
export const deleteReport = (id: string) => helperFetch<{ ok: true }>(`/api/reports/${encodeURIComponent(id)}`, { method: 'DELETE' });

/** Keep an exported file in the saved report's folder. */
export async function uploadFile(id: string, name: string, data: Blob | ArrayBuffer | Uint8Array): Promise<{ name: string; path: string }> {
  const body = data instanceof Blob ? data : new Blob([data as BlobPart]);
  return helperFetch(`/api/reports/${encodeURIComponent(id)}/files/${encodeURIComponent(name)}`, { method: 'PUT', body, timeout: 120_000 });
}

/** A file kept with a saved report, to download again. */
export async function fetchFile(id: string, name: string): Promise<Blob> {
  const response = await helperFetch<Response>(`/api/reports/${encodeURIComponent(id)}/files/${encodeURIComponent(name)}`, { raw: true, timeout: 120_000 });
  return response.blob();
}

export const listSchedules = () => helperFetch<{ schedules: Schedule[] }>('/api/schedules');
export const saveSchedule = (s: Schedule) => helperFetch<{ schedule: Schedule }>('/api/schedules', { json: s });
export const deleteSchedule = (id: string) => helperFetch<{ ok: true }>(`/api/schedules/${encodeURIComponent(id)}`, { method: 'DELETE' });

/** The next `count` run times of a schedule, from its start date (UI only: nothing runs them). */
export function upcomingRuns(s: Pick<Schedule, 'frequency' | 'day' | 'time' | 'startDate' | 'endDate'>, count = 4, from = new Date()): Date[] {
  const [hh, mm] = (s.time || '09:00').split(':').map(Number);
  const start = s.startDate ? new Date(`${s.startDate}T00:00:00`) : new Date(from);
  const end = s.endDate ? new Date(`${s.endDate}T23:59:59`) : undefined;
  let d = new Date(Math.max(start.getTime(), new Date(from.getFullYear(), from.getMonth(), from.getDate()).getTime()));
  d.setHours(hh || 0, mm || 0, 0, 0);
  const out: Date[] = [];
  const days = ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'];
  for (let guard = 0; out.length < count && guard < 800; guard++) {
    const ok =
      s.frequency === 'daily' ||
      (s.frequency === 'weekly' && days[d.getDay()] === (s.day || 'monday').toLowerCase()) ||
      (s.frequency === 'monthly' && d.getDate() === Math.min(28, Number(s.day) || 1));
    if (ok && d >= from && d >= start) {
      if (end && d > end) break;
      out.push(new Date(d));
    }
    d = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1, hh || 0, mm || 0);
  }
  return out;
}
