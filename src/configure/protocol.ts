import type { CompatReport } from '../report/compat';
import type { SheetSpec } from '../charts/suggest';
import type { Inventory, ReportTemplate } from '../report/template';
import type { AppliedFilter } from '../tableau/filters';
import type { ParameterValue } from '../tableau/parameters';
import type { SheetData } from '../tableau/sheets';

// Messages between the extension (main.ts) and the Configure dialog.
// Tableau passes only strings: the open payload in, the close payload out.

export interface ConfigureRequest {
  template: ReportTemplate; // already reconciled with the dashboard
  inventory: Inventory;
  report: CompatReport; // compatibility check: what didn't match (Fix mapping)
  /** 6b: first rows of each sheet (as read, before column settings), for the Proof view */
  samples?: Record<string, SheetData>;
  /** 5c: more rows (up to 2,000) of sheets that could carry a chart, for the Proof's charts */
  chartSamples?: Record<string, SheetData>;
  /** 5c-5: how each sheet is built (Rows, Columns, Marks cards), for "Suggest from the sheet" */
  specs?: Record<string, SheetSpec>;
  /** 6b: the dashboard's current filters and parameters, for the Proof view */
  context?: { filters: AppliedFilter[]; parameters: ParameterValue[]; tableauVersion: string };
  /** opened from the report builder: only these tabs (the builder has the report's pages, branding and each visual's settings) */
  only?: Array<'report' | 'branding' | 'sheets' | 'fields' | 'proof'>;
}

export type ConfigureResult = { action: 'save'; template: ReportTemplate } | { action: 'cancel' };
