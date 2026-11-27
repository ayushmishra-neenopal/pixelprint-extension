import { cleanColumnName, inferNumberStyle, numberStyleFormat } from '../report/columns';
import type { SheetData } from '../tableau/sheets';
import { isNumberType, TABLEAU_10 } from './model';
import { matchColumn, type SheetSpec, type SpecField } from './suggest';

// "Tableau visual from the sheet" for a PIE or a SCATTER PLOT. Office has both as native charts
// (PowerPoint, Word and Excel draw them with the same engine), so these sheets become editable
// Office charts. The data comes from the rows the sheet sends; Tableau's own drawing stays the
// PDF's picture, and the fallback when the Office chart can't be written.

export interface PieData {
  measure: string; // the Angle measure's label
  colorBy: string; // the Colour dimension's label
  slices: Array<{ label: string; value: number; color: string }>;
  numberFormat: string;
}

export interface ScatterData {
  xTitle: string; // the measure on Columns
  yTitle: string; // the measure on Rows
  xFormat: string;
  yFormat: string;
  colorBy?: string; // the Colour dimension's label (one series per value)
  groups: Array<{ name: string; color: string; points: Array<{ x: number; y: number }> }>;
  notes: string[];
}

/** Marks a scatter plot is drawn with. */
const SCATTER_MARKS = new Set(['circle', 'shape', 'automatic']);
/** More points than this and the picture is used (Office slows down, and nothing can be read). */
const MAX_POINTS = 5000;
const DEFAULT_COLOR = TABLEAU_10[0];

type Col = SheetData['columns'][number] & { i: number };

function cardOf(spec: SheetSpec): SheetSpec['marks'][number] | undefined {
  let cards = spec.marks;
  if (cards.length > 1 && cards[0].encodings.length === 0) cards = cards.slice(1);
  return cards.length === 1 ? cards[0] : undefined;
}

const formatOf = (raw: SheetData, c: Col, values: number[]) =>
  numberStyleFormat(
    inferNumberStyle(
      raw.rows.map((r) => r[c.i]).filter((x) => x && typeof x.value === 'number' && x.text !== '').slice(0, 200).map((x) => x!.text),
      values.every(Number.isInteger),
    ),
  );

/** The sheet as a pie (one pie: nothing on Rows or Columns), or undefined. */
export function buildPie(spec: SheetSpec, raw: SheetData): PieData | undefined {
  if (spec.rows.length > 0 || spec.columns.length > 0) return undefined;
  const card = cardOf(spec);
  if (!card || card.type.toLowerCase() !== 'pie') return undefined;
  const columns: Col[] = raw.columns.map((c, i) => ({ ...c, i }));
  const col = (f: SpecField) => matchColumn(columns, f);
  const enc = (type: string) => card.encodings.filter((e) => e.type.toLowerCase() === type);
  // the slices' measure: on Angle (or Size); else, when Tableau doesn't name it, the one measure the sheet sends
  const numericCols = columns.filter((c) => isNumberType(c.dataType));
  const angle =
    [...enc('angle'), ...enc('size'), ...enc('label'), ...enc('text')].map((e) => col(e.field)).find((c) => c && isNumberType(c.dataType)) ??
    (numericCols.length === 1 ? numericCols[0] : undefined);
  const color = enc('color').filter((e) => !e.field.continuous && e.field.role !== 'measure').map((e) => col(e.field)).find((c) => c && !isNumberType(c.dataType));
  if (!angle || !color) return undefined;

  const sums = new Map<string, number>();
  for (const r of raw.rows) {
    const v = r[angle.i]?.value;
    if (typeof v !== 'number') continue;
    const label = r[color.i]?.text || '(blank)';
    sums.set(label, (sums.get(label) ?? 0) + v);
  }
  // Office can't draw a negative slice (nor can Tableau): the picture is used
  if ([...sums.values()].some((v) => v < 0)) return undefined;
  const slices = [...sums.entries()].filter(([, v]) => v > 0).map(([label, value], k) => ({ label, value, color: TABLEAU_10[k % TABLEAU_10.length] }));
  if (slices.length === 0) return undefined;
  return { measure: cleanColumnName(angle.name), colorBy: cleanColumnName(color.name), slices, numberFormat: formatOf(raw, angle, slices.map((s) => s.value)) };
}

/** The sheet as a scatter plot (one measure on Rows, one on Columns, nothing else there), or undefined. */
export function buildScatter(spec: SheetSpec, raw: SheetData): ScatterData | undefined {
  const measure = (f: SpecField) => f.continuous && f.role === 'measure' && !/^Measure (Names|Values)$/.test(f.name);
  if (spec.rows.length !== 1 || spec.columns.length !== 1 || !measure(spec.rows[0]) || !measure(spec.columns[0])) return undefined;
  const card = cardOf(spec);
  if (!card || !SCATTER_MARKS.has(card.type.toLowerCase())) return undefined;
  const columns: Col[] = raw.columns.map((c, i) => ({ ...c, i }));
  const col = (f: SpecField) => matchColumn(columns, f);
  const xc = col(spec.columns[0]);
  const yc = col(spec.rows[0]);
  if (!xc || !yc || !isNumberType(xc.dataType) || !isNumberType(yc.dataType)) return undefined;
  const colorEnc = card.encodings.find((e) => e.type.toLowerCase() === 'color');
  const colorCol = colorEnc ? col(colorEnc.field) : undefined;
  const byColor = colorCol && !isNumberType(colorCol.dataType) ? colorCol : undefined;

  const groups = new Map<string, Array<{ x: number; y: number }>>();
  let count = 0;
  for (const r of raw.rows) {
    const x = r[xc.i]?.value;
    const y = r[yc.i]?.value;
    if (typeof x !== 'number' || typeof y !== 'number') continue;
    const g = byColor ? r[byColor.i]?.text || '(blank)' : cleanColumnName(yc.name);
    if (!groups.has(g)) groups.set(g, []);
    groups.get(g)!.push({ x, y });
    count++;
  }
  if (count === 0 || count > MAX_POINTS) return undefined;
  const notes: string[] = [];
  if (colorCol && !byColor) notes.push(`Colour by ${cleanColumnName(colorCol.name)} isn't copied: Office colours a scatter plot by series`);
  if (card.encodings.some((e) => e.type.toLowerCase() === 'size')) notes.push("Mark sizes aren't copied: every point is the same size");
  const all = [...groups.values()].flat();
  return {
    xTitle: cleanColumnName(xc.name),
    yTitle: cleanColumnName(yc.name),
    xFormat: formatOf(raw, xc, all.map((p) => p.x)),
    yFormat: formatOf(raw, yc, all.map((p) => p.y)),
    ...(byColor ? { colorBy: cleanColumnName(byColor.name) } : {}),
    groups: [...groups.entries()].map(([name, points], k) => ({ name, color: byColor ? TABLEAU_10[k % TABLEAU_10.length] : DEFAULT_COLOR, points })),
    notes,
  };
}
