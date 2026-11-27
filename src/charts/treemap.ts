import { cleanColumnName, inferNumberStyle, numberStyleFormat } from '../report/columns';
import type { SheetData } from '../tableau/sheets';
import { ramp, RAMP } from './crossTable';
import { isNumberType, TABLEAU_10 } from './model';
import { matchColumn, type SheetSpec, type SpecField } from './suggest';

// "Tableau visual from the sheet" for a TREEMAP. PowerPoint, Word and Excel (2016 and later) have
// a native Treemap chart (a "chartex" part, src/export/officeTreemap.ts), so the sheet becomes an
// editable Office treemap: the dimensions on the Marks card are its levels (the first one the
// outermost, as Tableau nests them), the measure on Size the rectangles' sizes, and the field
// on Colour each rectangle's colour. Tableau's own drawing stays the fallback picture that
// Office versions without treemaps show, and the PDF's picture.

export interface Treemap {
  key?: number; // set by an exporter: which treemap a placeholder picture stands for
  levels: string[]; // labels of the level fields, outermost first
  measure: string; // the Size measure's label
  rows: Array<{ path: string[]; value: number; fill?: string; ink?: string }>;
  numberFormat: string; // Office number format of the values
  colorBy?: string; // the Colour field's label
}

/** Tableau's default diverging palette (Orange-Blue), for a colour measure with both signs. */
const DIVERGING = ['#C4590F', '#F0A35E', '#EDEDED', '#7FA8CF', '#2A5783'];
const DIMENSION_ENCODINGS = new Set(['color', 'label', 'text', 'detail']);

/** The sheet as a treemap, or undefined when it isn't one (anything on Rows/Columns, no Size measure, no dimension). */
export function buildTreemap(spec: SheetSpec, raw: SheetData): Treemap | undefined {
  if (spec.rows.length > 0 || spec.columns.length > 0) return undefined;
  let cards = spec.marks;
  if (cards.length > 1 && cards[0].encodings.length === 0) cards = cards.slice(1);
  if (cards.length !== 1 || cards[0].type.toLowerCase() !== 'square') return undefined;
  const card = cards[0];
  const columns = raw.columns.map((c, i) => ({ ...c, i }));
  const col = (f: SpecField) => matchColumn(columns, f);
  const numeric = (c: (typeof columns)[number] | undefined) => !!c && isNumberType(c.dataType);

  const sizeCol = card.encodings.filter((e) => e.type.toLowerCase() === 'size').map((e) => col(e.field)).find(numeric);
  if (!sizeCol) return undefined;
  const levelCols: typeof columns = [];
  for (const e of card.encodings) {
    if (!DIMENSION_ENCODINGS.has(e.type.toLowerCase()) || e.field.role === 'measure' || e.field.continuous) continue;
    const c = col(e.field);
    if (c && !numeric(c) && !levelCols.some((x) => x.i === c.i)) levelCols.push(c);
  }
  if (levelCols.length === 0) return undefined;
  const colorEnc = card.encodings.find((e) => e.type.toLowerCase() === 'color');
  const colorCol = colorEnc ? col(colorEnc.field) : undefined;
  const colorMeasure = colorCol && numeric(colorCol) ? colorCol : undefined;
  const colorDim = colorCol && !numeric(colorCol) ? colorCol : undefined;

  // ---- one rectangle per path; rows on the same path are added up ----
  const byPath = new Map<string, { path: string[]; value: number; shade: number; shaded: boolean; hue: string }>();
  for (const r of raw.rows) {
    const v = r[sizeCol.i]?.value;
    if (typeof v !== 'number') continue;
    const path = levelCols.map((c) => r[c.i]?.text || '(blank)');
    const key = path.join('\u0000');
    const s = colorMeasure ? r[colorMeasure.i]?.value : undefined;
    const hit = byPath.get(key) ?? { path, value: 0, shade: 0, shaded: false, hue: colorDim ? r[colorDim.i]?.text || '(blank)' : '' };
    hit.value += v;
    if (typeof s === 'number') {
      hit.shade += s;
      hit.shaded = true;
    }
    byPath.set(key, hit);
  }
  // Office can't size a rectangle by zero or a negative number (Tableau leaves those out too)
  // Office numbers a treemap's points depth first, so each group's rows are kept together (in
  // the order the groups first appear), as Office expects them
  const order = new Map<string, number>();
  const prefixRank = (path: string[]) =>
    path.map((_, k) => {
      const key = path.slice(0, k + 1).join('\u0000');
      if (!order.has(key)) order.set(key, order.size);
      return order.get(key)!;
    });
  const ranked = [...byPath.values()].filter((x) => x.value > 0).map((x) => ({ x, rank: prefixRank(x.path) }));
  ranked.sort((a, b) => {
    for (let k = 0; k < a.rank.length; k++) if (a.rank[k] !== b.rank[k]) return a.rank[k] - b.rank[k];
    return 0;
  });
  const rects = ranked.map((r) => r.x);
  if (rects.length === 0) return undefined;

  // ---- colours ----
  const fills = new Map<(typeof rects)[number], string>();
  if (colorMeasure) {
    const all = rects.filter((x) => x.shaded).map((x) => x.shade);
    const min = Math.min(...all);
    const max = Math.max(...all);
    for (const x of rects) {
      if (!x.shaded) continue;
      if (min < 0 && max > 0) fills.set(x, ramp(x.shade < 0 ? 0.5 - (0.5 * x.shade) / min : 0.5 + (0.5 * x.shade) / max, DIVERGING));
      else fills.set(x, ramp(max === min ? 0.5 : (x.shade - min) / (max - min), RAMP));
    }
  } else if (colorDim) {
    const hues = [...new Set(rects.map((x) => x.hue))];
    for (const x of rects) fills.set(x, TABLEAU_10[hues.indexOf(x.hue) % TABLEAU_10.length]);
  }

  const texts = raw.rows.map((r) => r[sizeCol.i]).filter((c) => c && typeof c.value === 'number' && c.text !== '').slice(0, 200).map((c) => c!.text);
  const isInt = rects.every((x) => Number.isInteger(x.value));
  return {
    levels: levelCols.map((c) => cleanColumnName(c.name)),
    measure: cleanColumnName(sizeCol.name),
    rows: rects.map((x) => {
      const fill = fills.get(x);
      return { path: x.path, value: x.value, ...(fill ? { fill, ink: darkFill(fill) ? '#FFFFFF' : '#1F2933' } : {}) };
    }),
    numberFormat: numberStyleFormat(inferNumberStyle(texts, isInt)),
    ...(colorCol ? { colorBy: cleanColumnName(colorCol.name) } : {}),
  };
}

/** Whether white text reads better than dark text on a fill. */
function darkFill(hex: string): boolean {
  const [r, g, b] = [1, 3, 5].map((k) => parseInt(hex.slice(k, k + 2), 16) / 255);
  return 0.2126 * r + 0.7152 * g + 0.0722 * b < 0.55;
}
