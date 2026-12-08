import { presetText, shortNumber, type FormatPreset } from '../report/formats';
import type { SheetData } from '../tableau/sheets';
import { isNumberType } from './model';
import { matchColumn, type SheetSpec } from './suggest';

// "Tableau visual from the sheet" for a KPI card: a sheet with nothing on Rows or Columns, only
// fields on Text / Label, and one row of data (e.g. AGG(KPI Gross Revenue Value) and
// AGG(YoY Gross Revenue Text)). Tableau can't redraw text marks (createVizImageAsync), and a
// one-cell table reads as a table, not a KPI: PixelPrint draws a tile, the first number big and
// the other fields under it, as Tableau formats them. A picture in every format.

export interface KpiData {
  value: string; // the headline, formatted as in Tableau
  lines: string[]; // the other fields on Text, in the card's order
  field: string; // the headline's column (its format setting)
  number?: number; // the headline's value, when it's a number
}

/**
 * The headline as the report shows it. Tableau sends a value formatted by its FIELD's default
 * format: a number format set on the sheet (e.g. "$"#,##0,,.00M on the KPI's Text pill) never
 * reaches an extension. So: the format chosen for the column in PixelPrint; else ("Auto") a long
 * plain number is shortened as a KPI shows it (24,597,644.47 → 24.60M, a currency symbol kept).
 */
export function kpiValueText(kpi: KpiData, format: { format: FormatPreset; symbol: string } | undefined): string {
  const v = kpi.number;
  if (v === undefined) return kpi.value;
  if (format && format.format !== 'auto') return presetText(format.format, format.symbol || '$', v) ?? kpi.value;
  const plain = /^\s*(-?)([^\d\s.,-]*)\s*-?[\d,]+(\.\d+)?\s*$/.exec(kpi.value);
  if (!plain || Math.abs(v) < 1e4) return kpi.value;
  return `${v < 0 ? '-' : ''}${plain[2]}${shortNumber(Math.abs(v))}`;
}

const TEXT_MARKS = new Set(['text', 'automatic']);
const TEXT_ENCODINGS = new Set(['text', 'label']);

/** The sheet as a KPI card, or undefined. */
export function buildKpi(spec: SheetSpec, raw: SheetData): KpiData | undefined {
  if (spec.rows.length > 0 || spec.columns.length > 0) return undefined;
  const cards = spec.marks.filter((m) => m.encodings.length > 0);
  if (cards.length === 0 || !cards.every((m) => TEXT_MARKS.has(m.type.toLowerCase()))) return undefined;
  if (raw.rows.length !== 1) return undefined;
  const columns = raw.columns.map((c, i) => ({ ...c, i }));
  const fields = cards.flatMap((m) => m.encodings.filter((e) => TEXT_ENCODINGS.has(e.type.toLowerCase())).map((e) => e.field));
  const cols = [...new Map(fields.map((f) => matchColumn(columns, f)).filter((c) => !!c).map((c) => [c!.i, c!])).values()];
  if (cols.length === 0) return undefined;
  const row = raw.rows[0];
  const text = (i: number) => row[i]?.text ?? '';
  const head = cols.find((c) => isNumberType(c.dataType) && text(c.i) !== '') ?? cols[0];
  const v = row[head.i]?.value;
  return {
    value: text(head.i),
    lines: cols.filter((c) => c !== head).map((c) => text(c.i)).filter((t) => t.trim() !== ''),
    field: head.name,
    ...(typeof v === 'number' && Number.isFinite(v) ? { number: v } : {}),
  };
}

const FONT = 'Roboto, Helvetica, Arial, sans-serif';
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

const GOOD = '#2E8B57';
const BAD = '#C0392B';
const NEUTRAL = '#5B6573';
const INK = '#1F3A5F';

export interface KpiLook {
  /** the change arrow's colour: up is good (default), up is bad (costs), or neutral grey */
  change?: 'up-good' | 'up-bad' | 'neutral';
  /** the value's colour (#RRGGBB); default navy */
  valueColor?: string;
}

/** A change line: its direction (▲ ▼, + −) and the text after an arrow. */
function changeOf(line: string): { dir: 'up' | 'down' | undefined; arrow: boolean; text: string } {
  const t = line.trim();
  const arrow = /^([▲△↑▴⬆]|[▼▽↓▾⬇])\s*(.*)$/u.exec(t);
  if (arrow) return { dir: /[▲△↑▴⬆]/u.test(arrow[1]) ? 'up' : 'down', arrow: true, text: arrow[2] };
  if (/^\+/.test(t)) return { dir: 'up', arrow: false, text: t };
  if (/^[-−]\s*\d/.test(t)) return { dir: 'down', arrow: false, text: t };
  return { dir: undefined, arrow: false, text: t };
}

function toneOf(dir: 'up' | 'down' | undefined, change: KpiLook['change']): string {
  if (!dir || change === 'neutral') return NEUTRAL;
  const good = change === 'up-bad' ? dir === 'down' : dir === 'up';
  return good ? GOOD : BAD;
}

/**
 * The KPI tile as SVG (a picture: the PDF, the previews and Office). The arrow is DRAWN, not a ▲
 * character: the PDF's font (Roboto) has no triangles, they came out as empty boxes.
 */
export function kpiSvg(kpi: KpiData, look: KpiLook = {}, size = { width: 480, height: 170 }): { svg: string; width: number; height: number } {
  const { width, height } = size;
  // the headline as large as the tile lets it (≈ 0.6 em a character)
  const big = Math.max(20, Math.min(54, Math.floor((width - 40) / (Math.max(4, kpi.value.length) * 0.6))));
  const small = Math.max(12, Math.min(18, Math.round(big * 0.36)));
  const block = big + kpi.lines.length * (small + 8);
  let y = (height - block) / 2 + big * 0.82;
  const cx = width / 2;
  const valueColor = look.valueColor && /^#[0-9a-f]{6}$/i.test(look.valueColor) ? look.valueColor : INK;
  const parts = [`<text x="${cx}" y="${y.toFixed(1)}" text-anchor="middle" font-family="${FONT}" font-size="${big}" fill="${valueColor}">${esc(kpi.value)}</text>`];
  for (const line of kpi.lines) {
    y += small + 8 + (parts.length === 1 ? big * 0.1 : 0);
    const c = changeOf(line);
    const color = toneOf(c.dir, look.change);
    if (!c.arrow) {
      parts.push(`<text x="${cx}" y="${y.toFixed(1)}" text-anchor="middle" font-family="${FONT}" font-size="${small}" fill="${color}">${esc(c.text)}</text>`);
      continue;
    }
    // arrow + text, centred together (≈ 0.55 em a character)
    const tri = small * 0.72;
    const gap = small * 0.3;
    const textW = c.text.length * small * 0.55;
    const left = cx - (tri + gap + textW) / 2;
    const base = y - small * 0.08;
    const top = base - tri * 0.9;
    const points =
      c.dir === 'up'
        ? `${left},${base.toFixed(1)} ${(left + tri).toFixed(1)},${base.toFixed(1)} ${(left + tri / 2).toFixed(1)},${top.toFixed(1)}`
        : `${left},${top.toFixed(1)} ${(left + tri).toFixed(1)},${top.toFixed(1)} ${(left + tri / 2).toFixed(1)},${base.toFixed(1)}`;
    parts.push(
      `<polygon points="${points}" fill="${color}"/>`,
      `<text x="${(left + tri + gap).toFixed(1)}" y="${y.toFixed(1)}" font-family="${FONT}" font-size="${small}" fill="${color}">${esc(c.text)}</text>`,
    );
  }
  return { svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">${parts.join('')}</svg>`, width, height };
}
