import type { AppliedFilter } from '../tableau/filters';
import type { ParameterValue } from '../tableau/parameters';
import type { ReportThemeId } from './theme';

// Everything a report needs besides the sheet data: what was exported, when, under which
// filters. Filters/parameters arrive already shaped by the template (hidden ones removed,
// labels applied).
export interface ReportContext {
  dashboard: string; // Tableau dashboard name (for the fingerprint)
  title: string; // report title shown on the page
  subtitle: string;
  footerText: string;
  templateRevision: number;
  brandColor: string; // #RRGGBB
  logo: string; // data URL of the client logo; '' = PixelPrint placeholder
  negatives: 'tableau' | 'brackets' | 'minus';
  negativeRed?: boolean; // 5b: negative numbers in red
  coverPage?: boolean; // 5d
  coverNote?: string; // 5d
  contents?: boolean; // 5d
  contentsGroups?: boolean; // 5d (default true)
  watermark?: string; // 5d ('' / undefined = none)
  watermarkSkipFront?: boolean; // the report builder: no watermark on the cover and contents
  /** the report builder: the watermark as a picture (PNG data URL, the page's size) laid on top of each page */
  watermarkImage?: string;
  theme?: ReportThemeId; // 6e (default classic)
  zeroDash?: boolean; // 6f: zeros written "–"
  blockBorders?: boolean; // the builder's pages: a light rounded border around each visual
  accountingTotals?: boolean; // 6f: double underline under the final total
  generatedAt: Date;
  timeZone: string;
  filters: AppliedFilter[];
  parameters: ParameterValue[];
  tableauVersion: string;
}

/**
 * One fixed style for every date and count a report prints, whoever exports it. The browser's
 * own language differs per person (Tableau Desktop's built-in browser is en-US, a viewer's
 * Chrome on Tableau Cloud may be en-GB or en-IN), and the same report must look the same.
 * en-US matches the number styles (formats.ts) and every output tested so far.
 * The panel's own messages may still follow the browser.
 */
export const REPORT_LOCALE = 'en-US';

export function formatGenerated(ctx: ReportContext): string {
  const when = ctx.generatedAt.toLocaleString(REPORT_LOCALE, {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
  return `${when} (${ctx.timeZone})`;
}

/**
 * Only the filters that actually restrict this sheet. Dashboards often mix filtered and
 * unfiltered sheets; printing every dashboard filter on every section would make an
 * unfiltered number (e.g. a grand total) look filtered.
 */
export function filtersForSheet(ctx: ReportContext, sheet: string): AppliedFilter[] {
  return ctx.filters.filter((f) => f.sheets.includes(sheet));
}

export const NO_FILTERS_TEXT = 'No filters apply to this sheet';

/** Generation fingerprint (roadmap Q4): stored in the file's properties so the file explains itself. */
export function fingerprint(ctx: ReportContext, sheets: Array<{ sheet: string; rows: number }>): string {
  return JSON.stringify({
    tool: 'PixelPrint',
    dashboard: ctx.dashboard,
    title: ctx.title,
    templateRevision: ctx.templateRevision,
    generatedAt: ctx.generatedAt.toISOString(),
    timeZone: ctx.timeZone,
    tableauVersion: ctx.tableauVersion,
    parameters: Object.fromEntries(ctx.parameters.map((p) => [p.name, p.value])),
    sheets: sheets.map((s) => ({
      ...s,
      filters: Object.fromEntries(filtersForSheet(ctx, s.sheet).filter((f) => !f.isAll).map((f) => [f.field, f.description])),
    })),
  });
}
