import type { CompatReport } from '../report/compat';
import type { SheetSpec } from '../charts/suggest';
import type { Inventory, ReportTemplate } from '../report/template';
import type { AppliedFilter } from '../tableau/filters';
import type { ParameterValue } from '../tableau/parameters';
import type { SheetData } from '../tableau/sheets';
import type { ReportFormat } from '../ui/panelChrome';
import type { Session } from '../app/session';

// Messages between the extension (main.ts) and the PixelPrint window (the Configure dialog,
// redesigned as an app: Home, the report wizard, saved reports, schedules).
// Tableau passes only strings: the open payload in, the close payload out.

/** The screen the window opens on. */
export type AppRoute = 'home' | 'create' | 'saved' | 'jobs' | 'schedule';

/** A report kept in the project folder (helper/store.mjs), that the window is working on. */
export interface SavedRef {
  id: string;
  name: string;
}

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
  /** UI redesign: which screen, who is logged in, authoring or viewing, the saved report in use */
  route?: AppRoute;
  session?: Session;
  authoring?: boolean;
  saved?: SavedRef;
}

export type ConfigureResult =
  | {
      action: 'save';
      template: ReportTemplate;
      /** the saved report these settings belong to: exports are kept in its folder too */
      saved?: SavedRef;
      /** export these formats right away (with all rows, in the panel) */
      export?: ReportFormat[];
    }
  | { action: 'cancel'; saved?: SavedRef };
