import { cleanColumnName } from '../report/columns';
import type { Cell, SheetColumn, SheetData } from '../tableau/sheets';
import { isNumberType } from './model';
import { matchColumn, type SheetSpec, type SpecField } from './suggest';

// "Tableau visual from the sheet" for a sheet built on Measure Names / Measure Values: e.g. bars
// with Measure Values on Rows, Measure Names on Columns (and on Colour), one bar per measure.
// The rows arrive pivoted wide (report/pivot.ts: one column per measure), so the design matches
// no column ("none of its fields are in the data it sends"). Here the measures go back to LONG
// shape, one row per measure, with the design's Measure Names / Measure Values pointing at those
// two new columns; then the sheet is an ordinary bar / line chart for suggestFromSpec.

const NAMES = 'Measure Names';
const VALUES = 'Measure Values';
/** The two columns made here (not Tableau's names: suggestFromSpec leaves those out). */
export const MEASURE_FIELD: SpecField = { name: 'Measure', id: '[pixelprint].[measure]', role: 'dimension', continuous: false, dataType: 'string' };
export const VALUE_FIELD: SpecField = { name: 'Value', id: '[pixelprint].[value]', role: 'measure', continuous: true, dataType: 'float' };

/** The sheet with its measures as rows, and its design pointing at them; undefined when it doesn't use Measure Names and Values. */
export function unpivotMeasureNames(spec: SheetSpec, raw: SheetData): { spec: SheetSpec; raw: SheetData } | undefined {
  const shelves = [...spec.rows, ...spec.columns];
  if (!shelves.some((f) => f.name === VALUES) || ![...shelves, ...spec.marks.flatMap((m) => m.encodings.map((e) => e.field))].some((f) => f.name === NAMES)) return undefined;

  // the dimensions the design uses stay as they are; every other number the sheet sends is a measure
  const columns = raw.columns.map((c, i) => ({ ...c, i }));
  const used = [...shelves, ...spec.marks.flatMap((m) => m.encodings.map((e) => e.field))].filter((f) => f.name !== NAMES && f.name !== VALUES);
  const keep = [...new Set(used.filter((f) => f.role !== 'measure').map((f) => matchColumn(columns, f)?.i).filter((i): i is number => i !== undefined))];
  const measures = columns.filter((c) => isNumberType(c.dataType) && !keep.includes(c.i));
  if (measures.length === 0) return undefined;

  const measureCol: SheetColumn = { name: MEASURE_FIELD.name, id: MEASURE_FIELD.id, dataType: 'string' };
  const valueCol: SheetColumn = { name: VALUE_FIELD.name, id: VALUE_FIELD.id, dataType: measures.every((m) => m.dataType === 'int') ? 'int' : 'float' };
  const rows: Cell[][] = [];
  for (const r of raw.rows) {
    for (const m of measures) {
      const label = cleanColumnName(m.name);
      rows.push([...keep.map((i) => r[i]), { text: label, value: label }, r[m.i] ?? { text: '', value: null }]);
    }
  }
  const swap = (f: SpecField): SpecField => (f.name === NAMES ? MEASURE_FIELD : f.name === VALUES ? VALUE_FIELD : f);
  return {
    spec: {
      rows: spec.rows.map(swap),
      columns: spec.columns.map(swap),
      marks: spec.marks.map((m) => ({ ...m, encodings: m.encodings.map((e) => ({ ...e, field: swap(e.field) })) })),
    },
    raw: {
      ...raw,
      columns: [...keep.map((i) => raw.columns[i]), measureCol, valueCol],
      rows,
      totalRows: rows.length,
      isComplete: raw.isComplete,
    },
  };
}
