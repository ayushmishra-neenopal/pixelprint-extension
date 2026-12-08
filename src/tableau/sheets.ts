import type { Column, DataTable, DataValue, GetSummaryDataOptions, Worksheet } from '@tableau/extensions-api-types';
import type { SheetChart } from '../charts/model';
import type { CondRule, ResolvedScale } from '../report/conditional';
import type { FormatPreset } from '../report/formats';
import { isLongMeasures, pivotMeasures } from '../report/pivot';

// Plain, Tableau-free shape the rest of the app (preview, exporters) works with.
export interface SheetColumn {
  name: string; // Tableau's field name, e.g. "AGG(Amount (densified))"
  id: string;
  dataType: string; // string | int | float | bool | date | date-time | spatial
  label?: string; // header in the report (template); default: cleaned field name
  preset?: FormatPreset; // format override (template); undefined/'auto' = as in Tableau
  symbol?: string; // currency symbol for the currency presets
  group?: boolean; // 5a: the grouping column (template)
  total?: 'sum' | 'avg' | 'min' | 'max' | 'count'; // 5a: subtotal kind (template)
  rules?: CondRule[]; // 5b: conditional formatting (template)
  scale?: ResolvedScale; // colour scale, worked out over the column's numbers
  recordTitle?: boolean; // 5f: record heading column in a Form layout
}

export type NativeValue = string | number | boolean | Date | null;

export interface Cell {
  text: string; // formatted as the user sees it in Tableau ('' for null)
  value: NativeValue; // raw typed value for Excel (null for empty)
}

export interface SheetData {
  sheet: string; // Tableau worksheet name (used to match filters)
  displayName?: string; // title shown in the report, from the template
  columns: SheetColumn[];
  rows: Cell[][];
  totalRows: number; // rows in the sheet, even when `rows` holds only a preview
  isComplete: boolean; // false when `rows` was cut to a preview size
  layout?: {
    pageBreakPerGroup: boolean; // 5a
    grandTotal: boolean; // 5a
    form?: { perLine: 1 | 2 | 3; pageBreak: boolean }; // 5f: present = Form layout
  }; // from the template
  chart?: SheetChart; // 5c: built from ALL the sheet's columns before the column settings apply
}

// Summary data = what the sheet is showing, with filters/parameters already applied
// (≈ "Export data" on a Power BI visual). Selection is ignored so a clicked mark
// doesn't shrink the report.
const SUMMARY_OPTIONS: GetSummaryDataOptions = { ignoreSelection: true };

/**
 * Tableau mixes up summary-data readers that are open at the same time: with several sheets read
 * side by side (the panel's refresh, every builder block at once), a sheet came back with ANOTHER
 * sheet's columns and rows (Tableau Desktop 2025, the EPG test workbook: "KPI Gross Revenue" read
 * as Revenue Quality's four measures). The exports read one sheet after another and were right.
 * So every read of a sheet's data goes through here: one at a time, in the order asked.
 */
let readQueue: Promise<unknown> = Promise.resolve();
function oneAtATime<T>(task: () => Promise<T>): Promise<T> {
  const run = readQueue.then(task, task);
  readQueue = run.catch(() => undefined);
  return run;
}

export function readSheetPreview(worksheet: Worksheet, maxRows: number): Promise<SheetData> {
  return oneAtATime(() => readPreviewNow(worksheet, maxRows));
}

async function readPreviewNow(worksheet: Worksheet, maxRows: number): Promise<SheetData> {
  const reader = await worksheet.getSummaryDataReaderAsync(maxRows, SUMMARY_OPTIONS);
  try {
    if (reader.totalRowCount === 0) {
      return toSheetData(worksheet.name, await emptyColumns(worksheet), [], 0);
    }
    const firstPage = await reader.getPageAsync(0);
    return toSheetData(worksheet.name, firstPage.columns, firstPage.data, reader.totalRowCount);
  } finally {
    await reader.releaseAsync(); // always free Tableau's memory for the reader
  }
}

export function readSheetAll(worksheet: Worksheet): Promise<SheetData> {
  return oneAtATime(async () => {
    const reader = await worksheet.getSummaryDataReaderAsync(undefined, SUMMARY_OPTIONS);
    try {
      if (reader.totalRowCount === 0) {
        return toSheetData(worksheet.name, await emptyColumns(worksheet), [], 0);
      }
      const table: DataTable = await reader.getAllPagesAsync(); // official cap: 4M rows
      return toSheetData(worksheet.name, table.columns, table.data, reader.totalRowCount);
    } finally {
      await reader.releaseAsync();
    }
  });
}

/**
 * The sheet's report columns, for the template. Normally the field list; for a multi-measure
 * crosstab the measure names are data values, so a sample of rows is read and pivoted.
 */
export async function readSheetColumns(worksheet: Worksheet): Promise<Array<{ name: string; id: string; dataType: string }>> {
  const info = await oneAtATime(() => emptyColumns(worksheet));
  const plain = info.map((c) => ({ name: c.fieldName, id: c.fieldId, dataType: String(c.dataType) }));
  if (!isLongMeasures(plain)) return plain;
  try {
    const sample = await readSheetPreview(worksheet, INVENTORY_SAMPLE_ROWS);
    return sample.columns.map((c) => ({ name: c.name, id: c.id, dataType: c.dataType }));
  } catch {
    return plain;
  }
}

// Enough long rows to see every measure of a normal crosstab. Measures not seen here still
// export; they just appear at the end with default settings.
const INVENTORY_SAMPLE_ROWS = 5000;

async function emptyColumns(worksheet: Worksheet): Promise<Column[]> {
  try {
    return await worksheet.getSummaryColumnsInfoAsync();
  } catch {
    return [];
  }
}

function toSheetData(sheet: string, columns: Column[], data: DataValue[][], totalRows: number): SheetData {
  // Multi-measure crosstabs arrive as Measure Names / Measure Values pairs: turn them back into
  // one column per measure, as the sheet shows them.
  return pivotMeasures({
    sheet,
    columns: columns.map((c) => ({ name: c.fieldName, id: c.fieldId, dataType: String(c.dataType) })),
    rows: data.map((row) => row.map(toCell)),
    totalRows,
    isComplete: data.length >= totalRows,
  });
}

// Tableau marks empty cells with nativeValue null, value "%null%" and the text "Null".
export function isNull(v: DataValue): boolean {
  return v.nativeValue === null || v.nativeValue === undefined || v.value === '%null%' || v.value === null;
}

function toCell(v: DataValue): Cell {
  if (isNull(v)) return { text: '', value: null };
  const native = v.nativeValue as NativeValue;
  return { text: displayValue(v), value: native ?? null };
}

export function displayValue(v: DataValue): string {
  if (v.formattedValue !== undefined && v.formattedValue !== null) return v.formattedValue;
  return v.value === null || v.value === undefined ? '' : String(v.value);
}
