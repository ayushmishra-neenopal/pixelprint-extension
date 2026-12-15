import { cleanColumnName } from '../report/columns';
import type { SheetData } from '../tableau/sheets';
import { isNumberType } from './model';
import { matchColumn, type SheetSpec, type SpecField } from './suggest';

// "Tableau visual from the sheet" for a TEXT TABLE (crosstab) or a HIGHLIGHT TABLE: the sheet is
// rebuilt as a real table (editable in PowerPoint, Word and Excel), not a picture. Dimensions on
// Rows are the row headers, dimensions on Columns the column headers, the measure on Text/Label
// fills the cells with Tableau's own formatting (the summary data's formatted value). A
// measure on Colour (highlight table) shades each cell on a sequential palette, like Tableau's
// default Blue-Teal; a custom palette in the workbook isn't readable through the API.

export interface CrossCell {
  text: string; // as Tableau formats it
  value: number | null;
  fill?: string; // #RRGGBB (highlight tables)
  ink?: string; // text colour on the fill
}

export interface CrossTable {
  title: string;
  rowFields: string[]; // labels of the row header columns, e.g. ["Segment"]
  colField: string; // label above the column headers, e.g. "Region" ('' = none)
  colKeys: string[]; // column header values, e.g. ["Central", "East" …]; [measure] when nothing is on Columns
  rows: Array<{ keys: string[]; cells: Array<CrossCell | null> }>;
  numberFormat?: string; // not set: the exporters infer it from the texts
  highlight: boolean;
  notes: string[];
}

/** Marks a table is drawn with: Text (text table), Square (highlight table), Automatic. */
const TABLE_MARKS = new Set(['text', 'square', 'automatic']);
/** Tableau's default sequential palette (Blue-Teal), light → dark. */
export const RAMP = ['#BCE4D8', '#81C4CA', '#45A2B9', '#347FAB', '#2C5985'];
/** More cells than this and a table isn't a readable slide/page: the picture is used instead. */
const MAX_CELLS = 5000;

/**
 * The sheet as a cross table, or undefined when it isn't one (a measure on Rows/Columns makes
 * it a chart; another mark type is a chart too).
 */
/**
 * A sheet that Tableau shows as a plain table (one card of text marks) which isn't a cross table PixelPrint can
 * rebuild (a row-per-record list): its "Tableau visual" is the table itself, so it shows and exports as a table.
 */
export function isPlainTable(spec: SheetSpec, raw: SheetData): boolean {
  let cards = spec.marks;
  if (cards.length > 1 && cards[0].encodings.length === 0) cards = cards.slice(1);
  if (cards.length !== 1 || !TABLE_MARKS.has(cards[0].type.toLowerCase())) return false;
  if ([...spec.rows, ...spec.columns].some((f) => f.continuous && f.role === 'measure' && f.name !== 'Measure Values')) return false;
  return !buildCrossTable(spec, raw, '');
}

export function buildCrossTable(spec: SheetSpec, raw: SheetData, title: string): CrossTable | undefined {
  const columns = raw.columns.map((c, i) => ({ ...c, i }));
  const col = (f: SpecField) => (/^Measure (Names|Values)$/.test(f.name) ? columns.find((c) => c.name === f.name) : matchColumn(columns, f));
  // a continuous measure along an axis = a chart, not a table
  if ([...spec.rows, ...spec.columns].some((f) => f.continuous && f.role === 'measure' && f.name !== 'Measure Values')) return undefined;
  let cards = spec.marks;
  if (cards.length > 1 && cards[0].encodings.length === 0) cards = cards.slice(1);
  if (cards.length !== 1 || !TABLE_MARKS.has(cards[0].type.toLowerCase())) return undefined;
  const card = cards[0];

  const dims = (shelf: SpecField[]) => shelf.filter((f) => !f.continuous).map(col).filter((c): c is (typeof columns)[number] => !!c);
  const rowDims = dims(spec.rows);
  const colDims = dims(spec.columns);
  const enc = (types: string[]) => card.encodings.filter((e) => types.includes(e.type.toLowerCase()));
  // the cells' measure: on Text/Label, else Measure Values, else the colour measure
  const numeric = (c: (typeof columns)[number] | undefined) => !!c && (isNumberType(c.dataType) || c.name === 'Measure Values');
  const textCol = enc(['text', 'label']).map((e) => col(e.field)).find(numeric) ?? columns.find((c) => c.name === 'Measure Values');
  const colorCol = enc(['color']).filter((e) => e.field.continuous || e.field.role === 'measure').map((e) => col(e.field)).find(numeric);
  const measure = textCol ?? colorCol;
  if (!measure) return undefined;
  if (rowDims.length + colDims.length === 0 && raw.rows.length > 1) return undefined;

  // ---- pivot: row keys × column keys, in the order Tableau sends them ----
  const keyOf = (r: SheetData['rows'][number], ds: typeof rowDims) => ds.map((d) => r[d.i]?.text ?? '');
  const rowIndex = new Map<string, number>();
  const colIndex = new Map<string, number>();
  const rowKeys: string[][] = [];
  const colKeys: string[] = [];
  for (const r of raw.rows) {
    const rk = keyOf(r, rowDims);
    const ck = keyOf(r, colDims).join(' · ');
    if (!rowIndex.has(rk.join('\u0000'))) rowIndex.set(rk.join('\u0000'), rowKeys.push(rk) - 1);
    if (!colIndex.has(ck)) colIndex.set(ck, colKeys.push(ck) - 1);
  }
  if (rowKeys.length * colKeys.length > MAX_CELLS) return undefined;
  const grid: Array<Array<CrossCell | null>> = rowKeys.map(() => colKeys.map(() => null));
  const shade: number[][] = rowKeys.map(() => colKeys.map(() => NaN));
  for (const r of raw.rows) {
    const ri = rowIndex.get(keyOf(r, rowDims).join('\u0000'))!;
    const ci = colIndex.get(keyOf(r, colDims).join(' · '))!;
    const cell = r[measure.i];
    if (!cell || cell.value === null || cell.text === '') continue;
    grid[ri][ci] = { text: cell.text, value: typeof cell.value === 'number' ? cell.value : null };
    const c = colorCol ? r[colorCol.i]?.value : undefined;
    if (typeof c === 'number') shade[ri][ci] = c;
  }

  // ---- highlight: each cell's colour on the palette, by its colour measure ----
  const all = shade.flat().filter((x) => !Number.isNaN(x));
  const highlight = !!colorCol && all.length > 0;
  if (highlight) {
    const min = Math.min(...all);
    const max = Math.max(...all);
    grid.forEach((row, ri) =>
      row.forEach((cell, ci) => {
        const v = shade[ri][ci];
        if (!cell || Number.isNaN(v)) return;
        const t = max === min ? 0.5 : (v - min) / (max - min);
        cell.fill = ramp(t);
        cell.ink = t > 0.55 ? '#FFFFFF' : '#1F2933';
      }),
    );
  }

  const label = (c: { name: string }) => cleanColumnName(c.name);
  const noColumns = colDims.length === 0;
  return {
    title,
    rowFields: rowDims.map(label),
    colField: colDims.map(label).join(' · '),
    colKeys: noColumns ? [label(measure)] : colKeys,
    rows: rowKeys.map((keys, i) => ({ keys, cells: grid[i] })),
    highlight,
    notes: highlight ? ["Colours follow Tableau's default palette; a custom colour palette in the workbook isn't copied."] : [],
  };
}

/** A colour at t (0…1) along a list of stops. */
export function ramp(t: number, stops: string[] = RAMP): string {
  const x = Math.max(0, Math.min(1, t)) * (stops.length - 1);
  const i = Math.min(stops.length - 2, Math.floor(x));
  const f = x - i;
  const [a, b] = [stops[i], stops[i + 1]].map((h) => [1, 3, 5].map((k) => parseInt(h.slice(k, k + 2), 16)));
  return '#' + a.map((v, k) => Math.round(v + (b[k] - v) * f).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** The table as HTML, for the panel preview and the Proof (inline styles: no stylesheet needed). */
export function crossTableElement(t: CrossTable, fontPx = 12): HTMLElement {
  const table = document.createElement('table');
  table.style.cssText = `border-collapse:collapse;font-size:${fontPx}px;margin:4px 0;max-width:100%`;
  const nRow = Math.max(1, t.rowFields.length);
  const td = (text: string, css = '', tag: 'td' | 'th' = 'td') => {
    const c = document.createElement(tag);
    c.textContent = text;
    c.style.cssText = `padding:3px 8px;border-bottom:1px solid #D9E2EC;font-weight:normal;white-space:nowrap;${css}`;
    return c;
  };
  if (t.colField) {
    const tr = table.insertRow();
    for (let i = 0; i < nRow; i++) tr.appendChild(td('', 'border:0', 'th'));
    const th = td(t.colField, 'text-align:center;border:0', 'th');
    th.colSpan = t.colKeys.length;
    tr.appendChild(th);
  }
  const head = table.insertRow();
  for (let i = 0; i < nRow; i++) head.appendChild(td(t.rowFields[i] ?? '', 'text-align:left', 'th'));
  for (const k of t.colKeys) head.appendChild(td(k, 'text-align:right', 'th'));
  t.rows.slice(0, 200).forEach((r, ri) => {
    const tr = table.insertRow();
    const zebra = !t.highlight && ri % 2 === 1 ? 'background:#F5F7FA;' : '';
    for (let i = 0; i < nRow; i++) tr.appendChild(td(r.keys[i] ?? '', zebra));
    for (const c of r.cells) tr.appendChild(td(c?.text ?? '', `text-align:${isNumericCell(c) ? 'right' : 'left'};${c?.fill ? `background:${c.fill};color:${c.ink};` : zebra}`));
  });
  return table;
}

/** Number cells right, text left; for the exporters. */
export const isNumericCell = (c: CrossCell | null) => !!c && c.value !== null;
