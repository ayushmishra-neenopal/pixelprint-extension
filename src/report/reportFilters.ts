import type { Cell, SheetData } from '../tableau/sheets';
import { cleanColumnName } from './columns';

// The report builder's filters. They narrow what the dashboard shows: each visual's rows are
// read from Tableau as the dashboard filters them, then these keep only the rows wanted.
// Nothing changes on the dashboard. The report's filters apply to every visual that has the
// field; a visual can have its own filters instead.

export type DateUnit = 'day' | 'week' | 'month' | 'quarter' | 'year';

export interface ReportFilter {
  /** the field's name in Tableau's data (matched on each sheet; the cleaned name too) */
  field: string;
  kind: 'values' | 'range' | 'dates';
  /** values: the texts kept (or left out with `exclude`) */
  values?: string[];
  exclude?: boolean;
  /** range: numbers from … to (either may be empty) */
  min?: number | null;
  max?: number | null;
  /** dates: the last N units up to today, or from … to (YYYY-MM-DD) */
  last?: { n: number; unit: DateUnit };
  from?: string;
  to?: string;
}

/** A field the filters can use, with the values seen in the data (for the picker). */
export interface FieldInfo {
  name: string;
  label: string;
  type: 'text' | 'number' | 'date';
  values: string[];
  /** how many of the report's visuals have it */
  sheets: string[];
}

export const isNumberField = (t: string) => t === 'int' || t === 'float';
export const isDateField = (t: string) => t === 'date' || t === 'date-time';

/** The column a filter's field is on this sheet (-1: the sheet doesn't have it). */
export function columnOf(data: Pick<SheetData, 'columns'>, field: string): number {
  const exact = data.columns.findIndex((c) => c.name === field);
  if (exact >= 0) return exact;
  const clean = cleanColumnName(field).toLowerCase();
  return data.columns.findIndex((c) => cleanColumnName(c.name).toLowerCase() === clean);
}

/** The filters that apply to a sheet's data (those whose field it has). */
export function filtersOn(data: Pick<SheetData, 'columns'>, filters: ReportFilter[] | undefined): ReportFilter[] {
  return (filters ?? []).filter((f) => active(f) && columnOf(data, f.field) >= 0);
}

/** A filter that keeps something less than everything. */
export function active(f: ReportFilter): boolean {
  if (f.kind === 'values') return !!f.values?.length;
  if (f.kind === 'range') return f.min != null || f.max != null;
  return !!f.last?.n || !!f.from || !!f.to;
}

/** Only the rows the filters keep. The total follows (estimated when only a preview was read). */
export function applyReportFilters(data: SheetData, filters: ReportFilter[] | undefined): SheetData {
  const on = filtersOn(data, filters);
  if (!on.length) return data;
  const tests = on.map((f) => ({ i: columnOf(data, f.field), keep: keeper(f) }));
  const rows = data.rows.filter((r) => tests.every((t) => t.keep(r[t.i])));
  const totalRows = data.isComplete || !data.rows.length ? rows.length : Math.round((rows.length / data.rows.length) * data.totalRows);
  return { ...data, rows, totalRows };
}

function keeper(f: ReportFilter): (c: Cell | null | undefined) => boolean {
  if (f.kind === 'values') {
    const set = new Set((f.values ?? []).map((v) => v.trim().toLowerCase()));
    return (c) => set.has((c?.text ?? '').trim().toLowerCase()) !== !!f.exclude;
  }
  if (f.kind === 'range') {
    return (c) => {
      const v = typeof c?.value === 'number' ? c.value : null;
      if (v === null) return false;
      return (f.min == null || v >= f.min) && (f.max == null || v <= f.max);
    };
  }
  const [lo, hi] = dateBounds(f);
  return (c) => {
    const d = toTime(c);
    return d !== null && (lo === null || d >= lo) && (hi === null || d <= hi);
  };
}

/** A date filter's first and last moment (ms), null = open. */
export function dateBounds(f: ReportFilter, today = new Date()): [number | null, number | null] {
  if (f.last?.n) {
    const end = new Date(today.getFullYear(), today.getMonth(), today.getDate(), 23, 59, 59, 999);
    const start = new Date(today.getFullYear(), today.getMonth(), today.getDate());
    const n = f.last.n;
    if (f.last.unit === 'day') start.setDate(start.getDate() - (n - 1));
    else if (f.last.unit === 'week') start.setDate(start.getDate() - 7 * n + 1);
    else if (f.last.unit === 'month') start.setMonth(start.getMonth() - n, start.getDate() + 1);
    else if (f.last.unit === 'quarter') start.setMonth(start.getMonth() - 3 * n, start.getDate() + 1);
    else start.setFullYear(start.getFullYear() - n, start.getMonth(), start.getDate() + 1);
    return [start.getTime(), end.getTime()];
  }
  const day = (s: string | undefined, endOfDay: boolean) => {
    if (!s) return null;
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
    if (!m) return null;
    return new Date(+m[1], +m[2] - 1, +m[3], endOfDay ? 23 : 0, endOfDay ? 59 : 0, endOfDay ? 59 : 0, endOfDay ? 999 : 0).getTime();
  };
  return [day(f.from, false), day(f.to, true)];
}

function toTime(c: Cell | null | undefined): number | null {
  const v = c?.value;
  if (v instanceof Date) return v.getTime();
  if (typeof v === 'string') {
    const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(v);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]).getTime();
    const t = Date.parse(v);
    return Number.isNaN(t) ? null : t;
  }
  if (typeof v === 'number' && v > 1e11) return v; // ms since 1970
  return null;
}

const UNIT_LABEL: Record<DateUnit, [string, string]> = { day: ['day', 'days'], week: ['week', 'weeks'], month: ['month', 'months'], quarter: ['quarter', 'quarters'], year: ['year', 'years'] };

/** "Currency Code: USD, EUR", "Amount: 0 to 1,000", "Date: last 3 months". */
export function describeFilter(f: ReportFilter, label = cleanColumnName(f.field)): string {
  return `${label}: ${describeValue(f)}`;
}

export function describeValue(f: ReportFilter): string {
  if (f.kind === 'values') {
    const v = f.values ?? [];
    const list = v.length <= 4 ? v.join(', ') : `${v.slice(0, 3).join(', ')} +${v.length - 3} more`;
    return f.exclude ? `all but ${list}` : list;
  }
  const n = (x: number) => x.toLocaleString('en-US');
  if (f.kind === 'range') {
    if (f.min != null && f.max != null) return `${n(f.min)} to ${n(f.max)}`;
    return f.min != null ? `${n(f.min)} or more` : `${n(f.max!)} or less`;
  }
  if (f.last?.n) return f.last.n === 1 ? `this last ${UNIT_LABEL[f.last.unit][0]}` : `last ${f.last.n} ${UNIT_LABEL[f.last.unit][1]}`;
  if (f.from && f.to) return `${f.from} to ${f.to}`;
  return f.from ? `from ${f.from}` : `up to ${f.to}`;
}

/** The fields of the given sheets' data, merged by name, with their values (at most `max` each). */
export function fieldInfos(data: SheetData[], max = 400): FieldInfo[] {
  const out = new Map<string, FieldInfo & { seen: Set<string> }>();
  for (const d of data) {
    d.columns.forEach((c, i) => {
      if (c.name === 'Measure Names' || c.name === 'Measure Values') return;
      const label = cleanColumnName(c.name);
      const key = label.toLowerCase();
      const type = isNumberField(c.dataType) ? 'number' : isDateField(c.dataType) ? 'date' : 'text';
      let f = out.get(key);
      if (!f) {
        f = { name: c.name, label, type, values: [], sheets: [], seen: new Set() };
        out.set(key, f);
      }
      if (!f.sheets.includes(d.sheet)) f.sheets.push(d.sheet);
      if (type !== 'text') return;
      for (const r of d.rows) {
        const t = r[i]?.text ?? '';
        if (t && !f.seen.has(t) && f.seen.size < max) f.seen.add(t);
      }
    });
  }
  // One collator for every comparison: localeCompare with options builds a new one each call,
  // which costs ~30 ms per 400-value field on every report-panel draw. Same locale and options,
  // so the same order.
  const byText = new Intl.Collator(undefined, { numeric: true }).compare;
  return [...out.values()]
    .map(({ seen, ...f }) => ({ ...f, values: [...seen].sort(byText) }))
    .sort((a, b) => Number(a.type === 'number') - Number(b.type === 'number') || a.label.localeCompare(b.label));
}
