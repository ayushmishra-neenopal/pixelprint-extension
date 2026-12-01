// Turns Tableau's technical column names and formatted samples into
// report-friendly headers and Excel number formats.

const AGG_LABELS: Record<string, string> = {
  AGG: '',
  SUM: '',
  ATTR: '',
  NONE: '',
  USER: '',
  AVG: 'Avg. ',
  MIN: 'Min. ',
  MAX: 'Max. ',
  MEDIAN: 'Median ',
  CNT: 'Count of ',
  CNTD: 'Count Distinct of ',
  STDEV: 'Std. Dev. of ',
  VAR: 'Variance of ',
  YEAR: 'Year of ',
  QUARTER: 'Quarter of ',
  MONTH: 'Month of ',
  WEEK: 'Week of ',
  DAY: 'Day of ',
  MDY: '',
  TDY: '',
  TMN: 'Month of ',
  TQR: 'Quarter of ',
  TYR: 'Year of ',
};

/** "AGG(Amount (densified))" → "Amount (densified)", ".Grp As Of Date" → "Grp As Of Date" */
export function cleanColumnName(name: string): string {
  let result = name.trim();
  const match = /^([A-Z]+)\((.*)\)$/.exec(result);
  if (match && match[1] in AGG_LABELS) result = AGG_LABELS[match[1]] + match[2];
  return result.replace(/^\.+/, '').trim() || name;
}

export interface ColumnFormat {
  kind: 'number' | 'date' | 'text' | 'bool';
  excelFormat?: string;
  /**
   * The number to write is the one in Tableau's text, not its raw value: a BIN field's raw value
   * is the bin's index (0, 1, 2 …) while its text is the bin's start (0, 3, 5 … 27).
   */
  fromText?: boolean;
}

/**
 * The number a Tableau text shows ("$1,234.50" → 1234.5, "(12)" → -12, "45%" → 0.45,
 * "1.2K" → 1200), with how finely it is shown (half a step of its last digit), or undefined
 * when the text isn't a plain number.
 */
export function numberInText(text: string): { value: number; tolerance: number } | undefined {
  let t = text.trim();
  let negative = false;
  if (/^\(.*\)$/.test(t)) {
    negative = true;
    t = t.slice(1, -1).trim();
  }
  const m = /^([^\d\-+.]*?)\s*([-+−]?)\s*([^\d\-+.]*?)\s*(\d[\d,\s]*(?:\.\d+)?|\.\d+)\s*([KMB%]?)\s*[^\d]*$/i.exec(t);
  if (!m) return undefined;
  const [, , sign, , digits, unitRaw] = m;
  const plain = digits.replace(/[,\s]/g, '');
  const n = Number(plain);
  if (!Number.isFinite(n)) return undefined;
  const unit = unitRaw.toUpperCase();
  const scale = unit === 'K' ? 1e3 : unit === 'M' ? 1e6 : unit === 'B' ? 1e9 : unit === '%' ? 0.01 : 1;
  const decimals = plain.includes('.') ? plain.split('.')[1].length : 0;
  const value = (negative || sign === '-' || sign === '−' ? -n : n) * scale;
  return { value, tolerance: (0.5 * Math.pow(10, -decimals) * scale) + 1e-9 * Math.max(1, Math.abs(value)) };
}

/**
 * Whether a number column's raw values are something else than the numbers its texts show
 * (more than half the rows disagree beyond rounding): a bin's index under the bin's start.
 */
export function valuesDisagreeWithText(samples: Array<{ text: string; value: unknown }>): boolean {
  let compared = 0;
  let off = 0;
  for (const s of samples) {
    if (typeof s.value !== 'number' || !s.text) continue;
    const shown = numberInText(s.text);
    if (!shown) return false; // a text that isn't a number: keep the raw values
    compared++;
    if (Math.abs(shown.value - s.value) > shown.tolerance) off++;
    if (compared >= 200) break;
  }
  return compared > 0 && off * 2 > compared;
}

const NUMERIC_TYPES = new Set(['int', 'float']);
const DATE_TYPES = new Set(['date', 'date-time']);

/** Infer an Excel format by looking at how Tableau formatted the first non-empty values. */
export function inferColumnFormat(dataType: string, samples: Array<{ text: string; value: unknown }>): ColumnFormat {
  const present = samples.filter((s) => s.value !== null && s.text !== '').slice(0, 50);

  if (DATE_TYPES.has(dataType)) return { kind: 'date', excelFormat: inferDateFormat(dataType, present.map((s) => s.text)) };
  if (dataType === 'bool') return { kind: 'bool' };
  if (!NUMERIC_TYPES.has(dataType) || present.length === 0 || !present.every((s) => typeof s.value === 'number')) {
    return { kind: 'text' };
  }
  return {
    kind: 'number',
    excelFormat: inferNumberFormat(present.map((s) => s.text), dataType === 'int'),
    ...(valuesDisagreeWithText(present) ? { fromText: true } : {}),
  };
}

const UNIT_SCALING: Record<string, string> = { K: ',', M: ',,', B: ',,,' };

/** How Tableau writes the numbers of one column, read from its formatted texts. */
export interface NumberStyle {
  decimals: number;
  thousands: boolean;
  indian: boolean; // lakh/crore grouping 1,23,45,678
  percent: boolean;
  parens: boolean; // negatives as (1.00)
  minusAfterPrefix: boolean; // "$-1.00" (Tableau's default for currency) vs "-$1.00"
  prefix: string; // e.g. "$"
  unit: string; // K, M, B or ''
}

export function inferNumberFormat(texts: string[], isInt: boolean): string {
  return numberStyleFormat(inferNumberStyle(texts, isInt));
}

/** An Excel number format that writes numbers the way `style` describes (5c-4: the chart data's cells). */
export function numberStyleFormat(style: NumberStyle): string {
  const { decimals, thousands, indian, percent, parens, minusAfterPrefix, prefix, unit } = style;
  const frac = decimals > 0 ? '.' + '0'.repeat(decimals) : '';

  if (indian && !percent && !unit) {
    // Lakh/crore grouping (1,23,45,678) via conditional sections; negatives fall into the last one.
    const p = prefix ? `"${prefix}"` : '';
    return `[>=10000000]${p}##\\,##\\,##\\,##0${frac};[>=100000]${p}##\\,##\\,##0${frac};${p}##,##0${frac}`;
  }

  let digits = (thousands ? '#,##0' : '0') + frac;
  if (unit) digits += UNIT_SCALING[unit] + `"${unit}"`;
  if (percent) digits += '%';
  const p = prefix ? `"${prefix}"` : '';
  const base = p + digits;
  // Second section = how negatives look; Excel's default (no section) is "-$1.00".
  if (parens) return `${base};(${base})`;
  if (minusAfterPrefix && p) return `${base};${p}-${digits}`;
  return base;
}

const UNIT_DIVISOR: Record<string, number> = { K: 1e3, M: 1e6, B: 1e9 };

/**
 * Write a number the way Tableau writes the column it belongs to (for values Tableau never
 * formatted itself, e.g. subtotals): same prefix, decimals, grouping, unit, % and negatives.
 */
export function formatNumberLike(style: NumberStyle, value: number): string {
  let v = Math.abs(value);
  if (style.percent) v *= 100;
  if (style.unit) v /= UNIT_DIVISOR[style.unit];
  const digits = v.toLocaleString(style.indian ? 'en-IN' : 'en-US', {
    minimumFractionDigits: style.decimals,
    maximumFractionDigits: style.decimals,
    useGrouping: style.thousands || style.indian,
  });
  const body = `${digits}${style.unit}${style.percent ? '%' : ''}`;
  const negative = value < 0 && Number(digits.replace(/,/g, '')) !== 0; // "-0.00" reads as an error
  if (!negative) return style.prefix + body;
  if (style.parens) return `(${style.prefix}${body})`;
  if (style.minusAfterPrefix && style.prefix) return `${style.prefix}-${body}`;
  return `-${style.prefix}${body}`;
}

export function inferNumberStyle(texts: string[], isInt: boolean): NumberStyle {
  let decimals = 0;
  let thousands = false;
  let bigWithoutComma = false;
  let indian = false;
  let percent = false;
  let parens = false;
  let minusAfterPrefix = false;
  let prefix = '';
  let unit = '';

  for (const raw of texts) {
    // Normalise Unicode minus/dash variants; Tableau negatives can look like
    // "($1.00)", "-$1.00" or "$-1.00" depending on the number format.
    const t = raw.trim().replace(/[−‐-–]/g, '-');
    if (/^\(.*\)$/.test(t)) parens = true;
    if (/^[^\d\s(-]+\s?-\d/.test(t)) minusAfterPrefix = true;
    const body = t.replace(/^\(|\)$/g, '').replace(/-/g, '');
    const m = /^([^\d.,]*?)\s?([\d.,]+)\s?([KMB%]?)\s*$/.exec(body);
    if (!m) continue;
    const [, pre, num, suffix] = m;
    if (pre.trim() && !prefix) prefix = pre.trim();
    if (suffix === '%') percent = true;
    else if (suffix) unit = suffix;
    if (num.includes(',')) thousands = true;
    else if (/^\d{4,}/.test(num)) bigWithoutComma = true; // e.g. 2024: values ≥ 1,000 written without a separator
    if (/^\d{1,2},(\d{2},)*\d{2},\d{3}/.test(num)) indian = true; // 1,23,45,678
    const dot = num.indexOf('.');
    if (dot >= 0) decimals = Math.max(decimals, num.length - dot - 1);
  }

  if (isInt && !percent && !unit) decimals = 0;
  // No value ≥ 1,000 among the samples = no evidence either way: Tableau's defaults group
  // thousands, and it matters for totals, which are larger than the values they add up.
  if (!thousands && !bigWithoutComma) thousands = true;
  return { decimals, thousands, indian, percent, parens, minusAfterPrefix, prefix, unit };
}

/**
 * Replace the negative section of an Excel number format with the template's style.
 * Conditional formats (Indian lakh grouping) are left as they are.
 */
export function withNegativeStyle(format: string, style: 'tableau' | 'brackets' | 'minus'): string {
  if (style === 'tableau' || format.startsWith('[')) return format;
  const positive = format.split(';')[0];
  return style === 'brackets' ? `${positive};(${positive})` : `${positive};-${positive}`;
}

/**
 * 6f: add Excel's third (zero) section so zeros show as "–" while the cell stays the number 0.
 * A one-section format gets an explicit negative section ("-" + positive, Excel's default).
 * Conditional formats (Indian lakh grouping) are left as they are.
 */
export function withZeroDash(format: string): string {
  if (format.startsWith('[') || format === 'General') return format;
  const [positive, negative = `-${positive}`] = format.split(';');
  return `${positive};${negative};"–"`;
}

function inferDateFormat(dataType: string, texts: string[]): string {
  const t = texts[0]?.trim() ?? '';
  const time = dataType === 'date-time' ? ' hh:mm' : '';
  if (/^\d{1,2}-[A-Za-z]{3}-\d{2}$/.test(t)) return 'dd-mmm-yy' + time;
  if (/^\d{1,2}-[A-Za-z]{3}-\d{4}$/.test(t)) return 'dd-mmm-yyyy' + time;
  if (/^[A-Za-z]{3,9} \d{1,2}, \d{4}/.test(t)) return 'mmmm d, yyyy' + time;
  if (/^\d{4}-\d{2}-\d{2}/.test(t)) return 'yyyy-mm-dd' + time;
  if (/^\d{1,2}\/\d{1,2}\/\d{4}/.test(t)) return 'dd/mm/yyyy' + time;
  return 'dd-mmm-yyyy' + time;
}

/**
 * Excel stores dates without a time zone, and ExcelJS converts JS Dates using UTC.
 * Rebuild the date from the calendar values Tableau meant, so Excel shows the same day.
 */
export function toExcelDate(value: unknown): Date | null {
  if (value instanceof Date) {
    const midnightUtc = value.getUTCHours() === 0 && value.getUTCMinutes() === 0;
    return midnightUtc
      ? value
      : new Date(Date.UTC(value.getFullYear(), value.getMonth(), value.getDate(), value.getHours(), value.getMinutes(), value.getSeconds()));
  }
  if (typeof value === 'string') {
    const m = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?/.exec(value);
    if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] ?? 0), +(m[5] ?? 0), +(m[6] ?? 0)));
  }
  return null;
}
