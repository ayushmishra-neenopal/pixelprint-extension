import type { Worksheet } from '@tableau/extensions-api-types';
import { cleanColumnName } from '../report/columns';
import { localId } from '../report/compat';
import type { ChartSetting, ChartSeriesSetting, SeriesKind } from '../report/template';
import type { SheetData } from '../tableau/sheets';
import { defaultAgg, findColumn, isDateType, isNumberType } from './model';

// Phase 5c-5: "Suggest from the sheet". Tableau tells an extension how a worksheet is built
// (getVisualSpecificationAsync: the pills on Rows and Columns, and each Marks card with its
// mark type and encodings; no colours). This turns that into a first Chart setting. What the
// 5c-1 sheet specs showed (doc 22 §4.4): a dual-axis sheet has an "All" card plus one card per
// measure, NOT in Rows order and not naming its measure; a discrete dimension on Rows next to
// the measures is Tableau's small multiples; a field's id is the summary column's id.
// ≈ Power BI: reading a visual's field wells to rebuild it elsewhere.

/** A field as PixelPrint keeps it from the sheet's design. */
export interface SpecField {
  name: string;
  id: string;
  role: string; // 'dimension' | 'measure'
  continuous: boolean;
  dataType?: string;
}

/** A sheet's design, small enough to send to Configure. */
export interface SheetSpec {
  rows: SpecField[];
  columns: SpecField[];
  marks: Array<{ type: string; encodings: Array<{ type: string; field: SpecField }> }>;
}

/** The sheet's design, or undefined when Tableau can't tell (older versions, a failing sheet). */
export async function readSheetSpec(w: Worksheet): Promise<SheetSpec | undefined> {
  try {
    const v = await w.getVisualSpecificationAsync();
    type ApiField = { name: string; fieldId: string; role?: unknown; columnType?: unknown; dataType?: unknown };
    const f = (x: ApiField): SpecField => ({
      name: x.name,
      id: x.fieldId,
      role: String(x.role ?? ''),
      continuous: String(x.columnType ?? '') === 'continuous',
      ...(x.dataType ? { dataType: String(x.dataType) } : {}),
    });
    return {
      rows: (v.rowFields ?? []).map((x) => f(x as unknown as ApiField)),
      columns: (v.columnFields ?? []).map((x) => f(x as unknown as ApiField)),
      marks: (v.marksSpecifications ?? []).map((m) => ({
        type: String(m.primitiveType),
        encodings: (m.encodings ?? [])
          .filter((e) => (e as unknown as { field?: ApiField }).field)
          .map((e) => ({ type: String(e.type), field: f((e as unknown as { field: ApiField }).field) })),
      })),
    };
  } catch {
    return undefined;
  }
}

export interface Suggestion {
  chart: ChartSetting;
  /** What was read, in short phrases, e.g. "Grp As Of Date along the bottom" */
  why: string[];
}

type Column = { name: string; id?: string; dataType?: string };

const MEASURE_NAMES = /^(Measure Names|Measure Values)$/;
/** Mark types PixelPrint redraws as they look in Tableau (automatic = bars or a line, as Tableau picks). */
const STRICT_MARKS = new Set(['bar', 'line', 'area', 'automatic']);

/** The data column a field of the sheet's design is: by id (without data source or copy number), else by name. */
export function matchColumn<C extends Column>(columns: C[], f: SpecField): C | undefined {
  return columns.find((c) => c.id && (c.id === f.id || coreId(c.id) === coreId(f.id))) ?? columns.find((c) => c.name === f.name);
}
/** The id without its data source and without a dual-axis copy number ("…:qk:1]" → "…:qk]"). */
const coreId = (id: string | undefined) => localId(id)?.replace(/:\d+\]$/, ']');
/** A measure's name for matching a Marks card to it: no aggregation, "USD" or "(copy)", lower case. */
const looseName = (name: string) =>
  cleanColumnName(name)
    .toLowerCase()
    .replace(/\busd\b|\(copy\)/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();

/**
 * A Chart setting that matches how the sheet is built, or undefined when the sheet isn't a chart
 * PixelPrint can draw (a text table: no continuous measure on Rows or Columns).
 */
export function suggestFromSpec(spec: SheetSpec, columns: Column[], sample?: SheetData, options?: { strict?: boolean }): Suggestion | undefined {
  const colOf = (f: SpecField) => matchColumn(columns, f);
  // strict ("Tableau visual from the sheet"): only a visual PixelPrint draws the same way —
  // bars, lines, areas — becomes a chart; a pie, scatter, map … stays Tableau's picture
  if (options?.strict && spec.marks.some((k) => !STRICT_MARKS.has(k.type.toLowerCase()) && !(k.encodings.length === 0 && spec.marks.length > 1))) return undefined;
  const isMeasure = (f: SpecField) => f.role === 'measure' && f.continuous && !MEASURE_NAMES.test(f.name);
  const isDimension = (f: SpecField) => f.role !== 'measure' && !MEASURE_NAMES.test(f.name);
  const label = (c: Column) => cleanColumnName(c.name);

  // measures on Rows = vertical marks; measures only on Columns = horizontal bars
  const onRows = spec.rows.filter(isMeasure);
  const onColumns = spec.columns.filter(isMeasure);
  const horizontal = onRows.length === 0 && onColumns.length > 0;
  const measureShelf = horizontal ? spec.columns : spec.rows;
  const otherShelf = horizontal ? spec.rows : spec.columns;
  const measures: Array<{ f: SpecField; c: Column }> = [];
  for (const f of horizontal ? onColumns : onRows) {
    const c = colOf(f);
    if (c && isNumberType(c.dataType) && !measures.some((m) => m.c.name === c.name)) measures.push({ f, c });
  }
  if (measures.length === 0) return undefined;

  // x = the innermost dimension on the other shelf; another discrete dimension = one chart per value
  const dims = otherShelf.filter(isDimension).map((f) => ({ f, c: colOf(f) })).filter((d): d is { f: SpecField; c: Column } => !!d.c);
  const x = dims[dims.length - 1];
  if (!x) return undefined;
  const panelField = [...measureShelf.filter(isDimension), ...dims.slice(0, -1).map((d) => d.f)]
    .filter((f) => !f.continuous)
    .map(colOf)
    .find((c): c is Column => !!c && c.name !== x.c.name && !isNumberType(c.dataType));

  // ---- how each measure is drawn: its Marks card ----
  let cards = spec.marks;
  // dual axis / several measures: the first card is "All" (no encodings of its own)
  if (cards.length > measures.length && cards.length > 1 && cards[0].encodings.length === 0) cards = cards.slice(1);
  const kindOf = (type: string): SeriesKind | undefined => {
    const t = type.toLowerCase();
    if (t === 'bar' || t === 'ganttbar' || t === 'gantt-bar' || t === 'pie' || t === 'square') return 'column';
    if (t === 'line') return 'line';
    if (t === 'area') return 'area';
    if (t === 'circle' || t === 'shape') return 'line';
    return undefined; // automatic, text, map …
  };
  const fallback: SeriesKind = isDateType(x.c.dataType) ? 'line' : 'column';
  const kinds = new Map<string, SeriesKind>();
  if (cards.length === 1 || cards.length < measures.length) {
    for (const m of measures) kinds.set(m.c.name, kindOf(cards[0]?.type ?? '') ?? fallback);
  } else {
    // a card names its measure only through an encoding (label, tooltip …) of the same field or a copy of it
    const free = [...cards];
    for (const m of measures) {
      const card = free.find((k) => k.encodings.some((e) => coreId(e.field.id) === coreId(m.f.id) || looseName(e.field.name) === looseName(m.f.name)));
      if (card) {
        kinds.set(m.c.name, kindOf(card.type) ?? fallback);
        free.splice(free.indexOf(card), 1);
      }
    }
    for (const m of measures) if (!kinds.has(m.c.name)) kinds.set(m.c.name, kindOf(free.shift()?.type ?? '') ?? fallback);
  }

  // ---- a second axis: two measures drawn differently, or on very different scales ----
  const maxAbs = (c: Column) => {
    const i = sample ? findColumn(sample.columns, c) : -1;
    return i < 0 ? 0 : Math.max(0, ...sample!.rows.map((r) => Math.abs(typeof r[i]?.value === 'number' ? (r[i]!.value as number) : 0)));
  };
  let right = false;
  if (!horizontal && measures.length === 2) {
    const [a, b] = measures.map((m) => maxAbs(m.c));
    const differ = kinds.get(measures[0].c.name) !== kinds.get(measures[1].c.name);
    right = differ || (a > 0 && b > 0 && Math.max(a, b) / Math.min(a, b) > 5);
  }

  // ---- split by: a dimension on a card's Color, with at least two real values ----
  // (empty values don't count: a chart sheet's other mark layer leaves the field Null, e.g.
  // Type Code Description = "Closing Available" or Null in the sample workbook)
  const distinct = (c: Column) => {
    const i = sample ? findColumn(sample.columns, c) : -1;
    if (i < 0) return 2;
    return new Set(sample!.rows.map((r) => r[i]).filter((x) => x && x.value !== null && x.text !== '' && x.text !== 'Null').map((x) => x!.text)).size;
  };
  const split = spec.marks
    .flatMap((k) => k.encodings.filter((e) => e.type.toLowerCase() === 'color').map((e) => e.field))
    .filter((f) => isDimension(f) && !f.continuous)
    .map(colOf)
    .find((c): c is Column => !!c && !isNumberType(c.dataType) && c.name !== x.c.name && c.name !== panelField?.name && distinct(c) >= 2);

  // ---- the setting ----
  const series: ChartSeriesSetting[] = measures.map((m, i) => ({
    name: m.c.name,
    ...(m.c.id ? { id: m.c.id } : {}),
    kind: horizontal ? 'column' : kinds.get(m.c.name)!,
    axis: right && i === 1 ? 'right' : 'left',
    agg: defaultAgg(m.c.name),
  }));
  const allKinds = new Set(series.map((s) => s.kind));
  const type: ChartSetting['type'] = horizontal ? 'bar' : allKinds.size === 1 && !right ? series[0].kind : 'combo';
  const field = (c: Column) => ({ name: c.name, ...(c.id ? { id: c.id } : {}) });
  const chart: ChartSetting = {
    placement: 'above',
    type,
    x: field(x.c),
    series,
    ...(split ? { splitBy: field(split) } : {}),
    ...(panelField ? { panelBy: field(panelField) } : {}),
    grain: 'none',
    height: 'M',
    title: '',
    legend: true,
    labels: false,
    // Tableau stacks bars coloured by a dimension (and its areas); lines it doesn't
    ...(split && series.some((s) => s.kind === 'column') ? { stacked: true } : {}),
  };

  const drawn: Record<SeriesKind, string> = { column: horizontal ? 'bars' : 'columns', line: 'a line', area: 'an area' };
  const why = [
    `${label(x.c)} ${horizontal ? 'down the side' : 'along the bottom'}`,
    series.map((s) => `${cleanColumnName(s.name)} as ${drawn[s.kind]}${s.axis === 'right' ? ' on the right axis' : ''}`).join(', '),
    ...(split ? [`a colour per ${label(split)}${chart.stacked ? ', stacked' : ''}`] : []),
    ...(panelField ? [`one chart per ${label(panelField)}`] : []),
  ];
  return { chart, why };
}
