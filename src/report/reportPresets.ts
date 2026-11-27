import type { NegativeStyle, ReportTemplate } from './template';
import type { ReportThemeId } from './theme';

// Phase 6f: report presets. A preset is a one-click starting point that fills in several
// existing settings at once (like picking a Power BI report theme, plus the number
// conventions a finance team expects). Nothing is stored: the dialog shows a preset as
// selected while the settings match it, and "your own mix" once anything differs.
// A preset never touches content (title, sheets, columns, filters) or identity (logo, colour).

export type ReportPresetId = 'accounting' | 'financial' | 'listing';

export interface PresetSettings {
  theme: ReportThemeId;
  negatives: NegativeStyle;
  negativeRed: boolean;
  zeroDash: boolean;
  accountingTotals: boolean;
  coverPage: boolean;
  contents: boolean;
  orientation: ReportTemplate['pdf']['orientation'];
}

export const REPORT_PRESETS: Record<ReportPresetId, { name: string; useFor: string; sets: string; settings: PresetSettings }> = {
  accounting: {
    name: 'Accounting',
    useFor: 'Ledgers, trial balance, reconciliations',
    sets: 'Minimal table, negatives in brackets, zeros as –, double line under the total',
    settings: { theme: 'minimal', negatives: 'brackets', negativeRed: false, zeroDash: true, accountingTotals: true, coverPage: false, contents: false, orientation: 'auto' },
  },
  financial: {
    name: 'Financial report',
    useFor: 'Board packs, management and P&L reports',
    sets: 'Modern table, red negatives in brackets, cover page and contents',
    settings: { theme: 'modern', negatives: 'brackets', negativeRed: true, zeroDash: false, accountingTotals: false, coverPage: true, contents: true, orientation: 'auto' },
  },
  listing: {
    name: 'Data listing',
    useFor: 'Long transaction lists, audit extracts',
    // = PixelPrint's defaults, so a new report shows this preset as selected. Orientation stays
    // automatic: landscape above 6 columns, which is what wide listings need anyway.
    sets: 'Classic striped table, numbers as in Tableau, no cover page. The default',
    settings: { theme: 'classic', negatives: 'tableau', negativeRed: false, zeroDash: false, accountingTotals: false, coverPage: false, contents: false, orientation: 'auto' },
  },
};

export function presetSettingsOf(t: ReportTemplate): PresetSettings {
  return {
    theme: t.theme ?? 'classic',
    negatives: t.negatives,
    negativeRed: !!t.negativeRed,
    zeroDash: !!t.zeroDash,
    accountingTotals: !!t.accountingTotals,
    coverPage: !!t.coverPage,
    contents: !!t.contents,
    orientation: t.pdf.orientation,
  };
}

/** The preset these settings match exactly, or null ("your own mix"). */
export function matchPreset(s: PresetSettings): ReportPresetId | null {
  const keys = Object.keys(s) as Array<keyof PresetSettings>;
  for (const id of Object.keys(REPORT_PRESETS) as ReportPresetId[]) {
    if (keys.every((k) => REPORT_PRESETS[id].settings[k] === s[k])) return id;
  }
  return null;
}
