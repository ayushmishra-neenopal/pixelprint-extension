// Phase 6e: report themes, the look of tables in every output (PDF, Excel, Word, PowerPoint).
// The brand colour stays the template's (4b); a theme only decides how much of it is used
// and how dense the table looks. Picked in Configure… → Branding.

export type ReportThemeId = 'classic' | 'modern' | 'minimal';

export interface ReportTheme {
  id: ReportThemeId;
  name: string;
  description: string;
  headerFill: boolean; // header row filled with the brand colour (else brand text + rule)
  zebra: boolean; // alternate row shading
  rowLines: 'all' | 'light' | 'none'; // lines between data rows
  bandFill: boolean; // group bands (5a) tinted (else a brand underline)
  padY: number; // vertical cell padding in PDF points
}

export const THEMES: Record<ReportThemeId, ReportTheme> = {
  classic: {
    id: 'classic',
    name: 'Classic',
    description: 'Brand header, striped rows. Dense and familiar',
    headerFill: true,
    zebra: true,
    rowLines: 'all',
    bandFill: true,
    padY: 2.5,
  },
  modern: {
    id: 'modern',
    name: 'Modern',
    description: 'Brand header, no stripes, more air between rows',
    headerFill: true,
    zebra: false,
    rowLines: 'light',
    bandFill: true,
    padY: 4.5,
  },
  minimal: {
    id: 'minimal',
    name: 'Minimal',
    description: 'No fills, hairlines only. Prints well in black and white',
    headerFill: false,
    zebra: false,
    rowLines: 'none',
    bandFill: false,
    padY: 3,
  },
};

export function themeOf(id: ReportThemeId | undefined): ReportTheme {
  return THEMES[id ?? 'classic'] ?? THEMES.classic;
}
