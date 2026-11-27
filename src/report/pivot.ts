import type { Cell, SheetColumn, SheetData } from '../tableau/sheets';

// Tableau hands a multi-measure crosstab to extensions in LONG shape:
//   Currency Code | Measure Names | Measure Values
//   USD           | Amount        | 4,014,503,687.46
//   USD           | Amount USD    | 4,014,503,687.46
// (verified in Tableau Desktop 2026.1, Phase 4c). A report wants it WIDE, as the sheet shows it:
//   Currency Code | Amount | Amount USD | …
// ≈ Power Query "Pivot Column" on Measure Names with Measure Values as the values.

export const MEASURE_NAMES = 'Measure Names';
export const MEASURE_VALUES = 'Measure Values';

export function isLongMeasures(columns: Array<{ name: string }>): boolean {
  const names = columns.map((c) => c.name);
  return names.includes(MEASURE_NAMES) && names.includes(MEASURE_VALUES);
}

/** One column per measure, one row per combination of the other columns (first-seen order). */
export function pivotMeasures(data: SheetData): SheetData {
  if (!isLongMeasures(data.columns)) return data;
  const nameIdx = data.columns.findIndex((c) => c.name === MEASURE_NAMES);
  const valueIdx = data.columns.findIndex((c) => c.name === MEASURE_VALUES);
  const keyIdx = data.columns.map((_, i) => i).filter((i) => i !== nameIdx && i !== valueIdx);
  const valueCol = data.columns[valueIdx];

  const measures: string[] = [];
  const rows = new Map<string, { keys: Cell[]; values: Map<string, Cell> }>();
  for (const r of data.rows) {
    const measure = r[nameIdx]?.text ?? '';
    if (!measures.includes(measure)) measures.push(measure);
    const keys = keyIdx.map((i) => r[i]);
    const id = JSON.stringify(keys.map((c) => c?.text ?? ''));
    let row = rows.get(id);
    if (!row) rows.set(id, (row = { keys, values: new Map() }));
    row.values.set(measure, r[valueIdx]);
  }

  const empty: Cell = { text: '', value: null };
  const measureCols: SheetColumn[] = measures.map((m) => ({ name: m, id: `${valueCol.id}:${m}`, dataType: valueCol.dataType }));
  const wideRows = [...rows.values()].map((row) => [...row.keys, ...measures.map((m) => row.values.get(m) ?? empty)]);
  return {
    ...data,
    columns: [...keyIdx.map((i) => data.columns[i]), ...measureCols],
    rows: wideRows,
    // A preview holds only part of the long rows, so estimate the wide total.
    totalRows: data.isComplete ? wideRows.length : Math.ceil(data.totalRows / Math.max(1, measures.length)),
  };
}
