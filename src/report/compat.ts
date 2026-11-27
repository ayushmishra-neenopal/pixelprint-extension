import { cleanColumnName } from './columns';
import {
  defaultColumn,
  defaultSheet,
  defaultTemplate,
  type ChartField,
  type ChartSetting,
  type ColumnSetting,
  type FieldSetting,
  type Inventory,
  type InventoryColumn,
  type ReportTemplate,
  type SheetSetting,
} from './template';

// Template ↔ dashboard compatibility check (roadmap Q6, Phase 4d).
// Someone edits the workbook (renames a field, deletes a sheet) and the saved template still
// points at the old names. Like Power BI's "Fix this" on a visual whose field was renamed.
//
//   1. Match every saved item to the dashboard by NAME.
//   2. No name match: try its Tableau ID (sheet → dashboard zone id, column/filter → field id,
//      parameter → parameter id). An ID match = renamed in Tableau → fixed automatically.
//   3. Still nothing: an "orphan". Ranked look-alikes are offered in Configure… → Fix mapping.

export type IssueLevel = 'error' | 'warn' | 'info';
export type ItemKind = 'sheet' | 'column' | 'filter' | 'parameter';

export interface Candidate {
  name: string;
  score: number; // 0..1 name similarity
}

/** A template item with no counterpart on the dashboard. */
export interface Orphan {
  key: string; // unique within one check
  kind: ItemKind;
  name: string;
  sheet?: string; // columns: the sheet (current name)
  index: number; // position in the saved order (sheets, columns)
  setting: SheetSetting | ColumnSetting | FieldSetting;
  level: IssueLevel; // error = blocks export, warn = custom settings lost, info = nothing lost
  candidates: Candidate[]; // unmatched dashboard items of the same kind, most similar first
  chart?: boolean; // 5c-5: a column the sheet's chart draws
}

export interface Renamed {
  kind: ItemKind;
  sheet?: string;
  from: string;
  to: string;
}

export interface TypeChange {
  sheet: string;
  column: string;
  from: string;
  to: string;
}

export interface CompatReport {
  orphans: Orphan[];
  renamed: Renamed[]; // fixed automatically by ID
  typeChanges: TypeChange[];
}

export interface Reconciled {
  template: ReportTemplate;
  report: CompatReport;
}

export const emptyReport = (): CompatReport => ({ orphans: [], renamed: [], typeChanges: [] });

/** Below this similarity a candidate is listed but not called a suggestion. */
export const SUGGEST_THRESHOLD = 0.5;

/**
 * "[federated.0ipq…].[sum:Amount:qk]" → "[sum:Amount:qk]". Tableau documents that the data
 * source part changes when a data source is replaced; the rest survives a caption rename.
 */
export function localId(id: string | undefined): string | undefined {
  return id ? id.replace(/^\[[^\]]*\]\./, '') : undefined;
}

export function typeKind(dataType: string | undefined): 'number' | 'date' | 'text' {
  if (dataType === 'int' || dataType === 'float') return 'number';
  if (dataType?.startsWith('date')) return 'date';
  return 'text';
}

/** Name similarity 0..1 (Dice coefficient on letter pairs of the cleaned names). */
export function similarity(a: string, b: string): number {
  const norm = (s: string) => cleanColumnName(s).toLowerCase().replace(/[^a-z0-9]+/g, '');
  const x = norm(a);
  const y = norm(b);
  if (!x || !y) return 0;
  if (x === y) return 1;
  const pairs = (s: string) => Array.from({ length: Math.max(0, s.length - 1) }, (_, i) => s.slice(i, i + 2));
  const left = pairs(x);
  const pool = pairs(y);
  const total = left.length + pool.length;
  let hits = 0;
  for (const p of left) {
    const at = pool.indexOf(p);
    if (at >= 0) {
      hits++;
      pool.splice(at, 1);
    }
  }
  let score = total ? (2 * hits) / total : 0;
  if (x.includes(y) || y.includes(x)) score = Math.max(score, 0.8); // "Ledger" vs "Ledger Bal"
  return Math.round(score * 100) / 100;
}

function rank(name: string, pool: Array<{ name: string; dataType?: string }>, savedType?: string): Candidate[] {
  return pool
    .map((c) => {
      const typePenalty = savedType && c.dataType && typeKind(savedType) !== typeKind(c.dataType) ? 0.7 : 1;
      return { name: c.name, score: Math.round(similarity(name, c.name) * typePenalty * 100) / 100 };
    })
    .sort((a, b) => b.score - a.score || a.name.localeCompare(b.name));
}

/** Pair saved items with current ones: same name first, then same ID. */
function match<S extends { name: string }, C extends { name: string }>(
  saved: S[],
  current: C[],
  savedId: (s: S) => string | undefined,
  currentId: (c: C) => string | undefined,
): { pairs: Map<S, C>; unclaimed: C[] } {
  const pairs = new Map<S, C>();
  const claimed = new Set<string>();
  for (const s of saved) {
    const c = current.find((x) => x.name === s.name && !claimed.has(x.name));
    if (c) {
      pairs.set(s, c);
      claimed.add(c.name);
    }
  }
  for (const s of saved) {
    const id = savedId(s);
    if (pairs.has(s) || !id) continue;
    const c = current.find((x) => !claimed.has(x.name) && currentId(x) === id);
    if (c) {
      pairs.set(s, c);
      claimed.add(c.name);
    }
  }
  return { pairs, unclaimed: current.filter((c) => !claimed.has(c.name)) };
}

const columnCustomised = (c: ColumnSetting) =>
  !c.show || !!c.label.trim() || c.format !== 'auto' || !!c.group || (!!c.total && c.total !== 'none') || !!c.rules?.length || !!c.recordTitle;

/** 5c-5: the chart's fields (x axis, split, one chart per, measures). */
const chartFields = (chart: ChartSetting | undefined) => (chart && chart.placement !== 'none' ? [chart.x, chart.splitBy, chart.panelBy, ...chart.series].filter((f): f is ChartField => !!f) : []);

/** 5c-5: whether the sheet's chart draws this column (then losing it matters, like a custom setting). */
export const usedByChart = (chart: ChartSetting | undefined, column: string) => chartFields(chart).some((f) => f.name === column);

/** 5c-5: point the chart's fields at a column's new name (a rename followed by id, or a Fix mapping). */
export function renameChartField(chart: ChartSetting | undefined, from: string, to: string, id: string | undefined): void {
  for (const f of chartFields(chart)) {
    if (f.name !== from) continue;
    f.name = to;
    if (id) f.id = id;
    else delete f.id;
  }
}

/** Line a sheet's saved column settings up with its current columns (and follow renames in its chart, 5c-5). */
export function reconcileColumns(sheet: string, saved: ColumnSetting[], now: InventoryColumn[], report: CompatReport, chart?: ChartSetting): ColumnSetting[] {
  const { pairs, unclaimed } = match(saved, now, (s) => localId(s.id), (c) => localId(c.id));
  const kept: ColumnSetting[] = [];
  saved.forEach((s, index) => {
    const c = pairs.get(s);
    if (!c) {
      report.orphans.push({
        key: `column|${sheet}|${s.name}`,
        kind: 'column',
        name: s.name,
        sheet,
        index,
        setting: s,
        level: columnCustomised(s) || usedByChart(chart, s.name) ? 'warn' : 'info',
        candidates: rank(s.name, unclaimed, s.dataType),
        ...(usedByChart(chart, s.name) ? { chart: true } : {}),
      });
      return;
    }
    if (c.name !== s.name) {
      report.renamed.push({ kind: 'column', sheet, from: s.name, to: c.name });
      renameChartField(chart, s.name, c.name, c.id);
    }
    if (s.dataType && typeKind(s.dataType) !== typeKind(c.dataType)) {
      report.typeChanges.push({ sheet, column: c.name, from: s.dataType, to: c.dataType });
    }
    kept.push({ ...defaultColumn(c), ...s, name: c.name, id: c.id, dataType: c.dataType });
  });
  return [...kept, ...unclaimed.map(defaultColumn)];
}

function reconcileFields(
  kind: 'filter' | 'parameter',
  savedMap: Record<string, FieldSetting> | undefined,
  current: Array<{ name: string; id?: string }>,
  fresh: Record<string, FieldSetting>,
  report: CompatReport,
): Record<string, FieldSetting> {
  const idOf = kind === 'filter' ? localId : (id?: string) => id;
  const saved = Object.entries(savedMap ?? {}).map(([name, setting]) => ({ name, setting }));
  const { pairs, unclaimed } = match(saved, current, (s) => idOf(s.setting.id), (c) => idOf(c.id));
  const out = { ...fresh };
  for (const s of saved) {
    const c = pairs.get(s);
    if (!c) {
      // Filters show by default, parameters are opt-in: "customised" = differs from that default.
      const customised = kind === 'filter' ? !s.setting.show || !!s.setting.label.trim() : s.setting.show;
      report.orphans.push({
        key: `${kind}||${s.name}`,
        kind,
        name: s.name,
        index: 0,
        setting: s.setting,
        level: customised ? 'warn' : 'info',
        candidates: rank(s.name, unclaimed),
      });
      continue;
    }
    if (c.name !== s.name) report.renamed.push({ kind, from: s.name, to: c.name });
    out[c.name] = { ...s.setting, id: c.id };
  }
  return out;
}

/**
 * Line a saved template up with the dashboard as it is now: keep the author's order and
 * settings, follow renames by ID, add what appeared since, report what vanished.
 */
export function reconcile(saved: ReportTemplate | null, inv: Inventory): Reconciled {
  const fresh = defaultTemplate(inv);
  const report = emptyReport();
  if (!saved) return { template: fresh, report };

  const zone = (z: number | undefined) => (z === undefined ? undefined : String(z));
  const { pairs, unclaimed } = match(saved.sheets, inv.sheets, (s) => zone(s.zoneId), (c) => zone(c.zoneId));
  const sheets: SheetSetting[] = [];
  saved.sheets.forEach((s, index) => {
    const now = pairs.get(s);
    if (!now) {
      report.orphans.push({
        key: `sheet||${s.name}`,
        kind: 'sheet',
        name: s.name,
        index,
        setting: s,
        level: s.include ? 'error' : 'info',
        candidates: rank(s.name, unclaimed),
      });
      return;
    }
    if (now.name !== s.name) report.renamed.push({ kind: 'sheet', from: s.name, to: now.name });
    // templates saved before 4c have no columns
    const chart = s.chart ? structuredClone(s.chart) : undefined;
    sheets.push({ ...s, name: now.name, zoneId: now.zoneId, columns: reconcileColumns(now.name, s.columns ?? [], now.columns, report, chart), ...(chart ? { chart } : {}) });
  });
  sheets.push(...unclaimed.map(defaultSheet));

  return {
    template: {
      ...fresh,
      ...saved,
      sheets,
      filters: reconcileFields('filter', saved.filters, inv.filters.map((f) => ({ name: f.field, id: f.id })), fresh.filters, report),
      parameters: reconcileFields('parameter', saved.parameters, inv.parameters, fresh.parameters, report),
      pdf: { ...fresh.pdf, ...saved.pdf },
      branding: { ...fresh.branding, ...saved.branding }, // templates saved before 4b have none
    },
    report,
  };
}

/**
 * "Fix mapping": give an orphan's saved settings to a dashboard item the author picked.
 * Changes `tpl` in place. Returns what the fix itself turned up (e.g. the columns of a
 * re-pointed sheet that don't match either).
 */
export function applyFix(tpl: ReportTemplate, inv: Inventory, orphan: Orphan, target: string): CompatReport {
  const report = emptyReport();
  if (orphan.kind === 'sheet') {
    const now = inv.sheets.find((s) => s.name === target);
    if (!now) return report;
    const s = orphan.setting as SheetSetting;
    const chart = s.chart ? structuredClone(s.chart) : undefined;
    const fixed: SheetSetting = { ...s, name: target, zoneId: now.zoneId, columns: reconcileColumns(target, s.columns ?? [], now.columns, report, chart), ...(chart ? { chart } : {}) };
    place(tpl.sheets, (x) => x.name === target, fixed, orphan.index);
  } else if (orphan.kind === 'column') {
    const sheet = tpl.sheets.find((s) => s.name === orphan.sheet);
    const now = inv.sheets.find((s) => s.name === orphan.sheet)?.columns.find((c) => c.name === target);
    if (!sheet || !now) return report;
    const s = orphan.setting as ColumnSetting;
    if (s.dataType && typeKind(s.dataType) !== typeKind(now.dataType)) {
      report.typeChanges.push({ sheet: sheet.name, column: target, from: s.dataType, to: now.dataType });
    }
    place(sheet.columns, (x) => x.name === target, { ...s, name: target, id: now.id, dataType: now.dataType }, orphan.index);
    renameChartField(sheet.chart, orphan.name, target, now.id); // 5c-5: the chart follows the column
  } else {
    const id = orphan.kind === 'filter' ? inv.filters.find((f) => f.field === target)?.id : inv.parameters.find((p) => p.name === target)?.id;
    const map = orphan.kind === 'filter' ? tpl.filters : tpl.parameters;
    map[target] = { ...(orphan.setting as FieldSetting), id };
  }
  return report;
}

/** Replace the default entry for `item` and put it back where the author had it. */
function place<T>(list: T[], isTarget: (x: T) => boolean, item: T, index: number): void {
  const at = list.findIndex(isTarget);
  if (at >= 0) list.splice(at, 1);
  list.splice(Math.min(index, list.length), 0, item);
}

export interface Issue {
  level: IssueLevel;
  text: string;
}

export function blocksExport(report: CompatReport): boolean {
  return report.orphans.some((o) => o.level === 'error');
}

export function orphanLabel(o: Orphan): string {
  return o.kind === 'column' ? `Column "${o.name}" (sheet "${o.sheet}")` : `${o.kind[0].toUpperCase()}${o.kind.slice(1)} "${o.name}"`;
}

/** Plain-language lines for the panel and the log. */
export function describeIssues(report: CompatReport): Issue[] {
  const issues: Issue[] = report.orphans.map((o) => {
    const best = o.candidates[0];
    const hint = best && best.score >= SUGGEST_THRESHOLD ? ` Renamed? Most similar now: "${best.name}".` : '';
    const effect =
      o.level === 'error'
        ? ' Report export is blocked until an author fixes it (Configure… → Fix mapping).'
        : o.chart
          ? ' The chart uses it, so the chart may not be drawn until an author points it at the new column (Configure… → Fix mapping).'
          : o.level === 'warn'
            ? ' Its custom settings are not applied.'
            : '';
    return { level: o.level, text: `${orphanLabel(o)} is no longer on this dashboard.${hint}${effect}` };
  });
  for (const r of report.renamed) {
    const where = r.kind === 'column' ? ` (sheet "${r.sheet}")` : '';
    issues.push({ level: 'info', text: `${r.kind[0].toUpperCase()}${r.kind.slice(1)} renamed in Tableau: "${r.from}" → "${r.to}"${where}. Settings kept automatically.` });
  }
  for (const t of report.typeChanges) {
    issues.push({
      level: 'warn',
      text: `Column "${t.column}" (sheet "${t.sheet}") changed from ${typeKind(t.from)} to ${typeKind(t.to)}. Its format setting may no longer apply.`,
    });
  }
  const order: Record<IssueLevel, number> = { error: 0, warn: 1, info: 2 };
  return issues.sort((a, b) => order[a.level] - order[b.level]);
}
