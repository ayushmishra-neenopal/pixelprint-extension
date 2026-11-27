import { toExcelDate } from './columns';

// Column format overrides (template, Phase 4c). 'auto' keeps Tableau's formatting.
// Each preset maps to one Excel number format AND one PDF text rendering, so both agree.

export type FormatPreset = 'auto' | 'int' | 'dec2' | 'pct0' | 'pct1' | 'cur0' | 'cur2' | 'date-dmy' | 'date-iso' | 'date-slash';

export const PRESETS: Array<{ id: FormatPreset; label: string; kind: 'any' | 'number' | 'date' }> = [
  { id: 'auto', label: 'Auto (as in Tableau)', kind: 'any' },
  { id: 'int', label: 'Whole number 1,235', kind: 'number' },
  { id: 'dec2', label: '2 decimals 1,234.57', kind: 'number' },
  { id: 'pct0', label: 'Percent 12%', kind: 'number' },
  { id: 'pct1', label: 'Percent 12.3%', kind: 'number' },
  { id: 'cur0', label: 'Currency $1,235', kind: 'number' },
  { id: 'cur2', label: 'Currency $1,234.57', kind: 'number' },
  { id: 'date-dmy', label: 'Date 01-Dec-2024', kind: 'date' },
  { id: 'date-iso', label: 'Date 2024-12-01', kind: 'date' },
  { id: 'date-slash', label: 'Date 01/12/2024', kind: 'date' },
];

export function presetKind(p: FormatPreset): 'any' | 'number' | 'date' {
  return PRESETS.find((x) => x.id === p)?.kind ?? 'any';
}

/** Excel number format for a preset (undefined for 'auto'). */
export function presetExcelFormat(p: FormatPreset, symbol: string): string | undefined {
  const s = `"${symbol.replace(/"/g, '')}"`;
  switch (p) {
    case 'int':
      return '#,##0';
    case 'dec2':
      return '#,##0.00';
    case 'pct0':
      return '0%';
    case 'pct1':
      return '0.0%';
    case 'cur0':
      return `${s}#,##0`;
    case 'cur2':
      return `${s}#,##0.00`;
    case 'date-dmy':
      return 'dd-mmm-yyyy';
    case 'date-iso':
      return 'yyyy-mm-dd';
    case 'date-slash':
      return 'dd/mm/yyyy';
    default:
      return undefined;
  }
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/**
 * Text for the PDF/preview in a preset; null = keep Tableau's text (auto, or the value
 * doesn't fit the preset, e.g. a date preset on a text column). Negatives come out as
 * "-$1,234.00"; the template's negative style is applied afterwards.
 */
export function presetText(p: FormatPreset, symbol: string, value: unknown): string | null {
  const kind = presetKind(p);
  if (kind === 'number') {
    if (typeof value !== 'number' || !Number.isFinite(value)) return null;
    const neg = value < 0 ? '-' : '';
    const abs = Math.abs(value);
    const fixed = (v: number, d: number) => v.toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d });
    switch (p) {
      case 'int':
        return neg + fixed(abs, 0);
      case 'dec2':
        return neg + fixed(abs, 2);
      case 'pct0':
        return neg + fixed(abs * 100, 0) + '%';
      case 'pct1':
        return neg + fixed(abs * 100, 1) + '%';
      case 'cur0':
        return neg + symbol + fixed(abs, 0);
      case 'cur2':
        return neg + symbol + fixed(abs, 2);
    }
  }
  if (kind === 'date') {
    const d = toExcelDate(value);
    if (!d) return null;
    const dd = String(d.getUTCDate()).padStart(2, '0');
    const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
    const yyyy = d.getUTCFullYear();
    if (p === 'date-dmy') return `${dd}-${MONTHS[d.getUTCMonth()]}-${yyyy}`;
    if (p === 'date-iso') return `${yyyy}-${mm}-${dd}`;
    return `${dd}/${mm}/${yyyy}`;
  }
  return null;
}
