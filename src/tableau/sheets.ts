import type { Column, DataTable, DataValue, GetSummaryDataOptions, Worksheet } from '@tableau/extensions-api-types';
import type { SheetChart } from '../charts/model';
import type { CondRule, ResolvedScale } from '../report/conditional';
import type { FormatPreset } from '../report/formats';
import type { TableStyle } from '../report/tableStyle';
import { log } from '../log';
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
    style?: TableStyle; // the table's font, text size and colours (absent: the report's look)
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
/**
 * One read after another. Each has a time limit: a read Tableau never answers fails (naming the
 * sheet) and the next one goes ahead, instead of every read after it waiting for ever (the panel
 * stuck at "Reading the dashboard…", Export never enabled).
 */
function oneAtATime<T>(what: string, limitMs: number, task: () => Promise<T>): Promise<T> {
  const timed = () =>
    new Promise<T>((resolve, reject) => {
      const started = performance.now();
      const timer = setTimeout(() => {
        log(`Tableau didn't answer reading ${what} within ${Math.round(limitMs / 1000)} s: skipped`, 'warn');
        reject(new Error(`Tableau didn't answer reading ${what} within ${Math.round(limitMs / 1000)} s`));
      }, limitMs);
      task().then(
        (v) => {
          clearTimeout(timer);
          const ms = Math.round(performance.now() - started);
          if (ms > 5000) log(`Reading ${what} took ${(ms / 1000).toFixed(1)} s`, 'warn');
          resolve(v);
        },
        (err: unknown) => {
          clearTimeout(timer);
          reject(err);
        },
      );
    });
  const run = readQueue.then(timed, timed);
  readQueue = run.catch(() => undefined);
  return run;
}

const PREVIEW_LIMIT_MS = 45_000;
const ALL_ROWS_LIMIT_MS = 300_000; // every row of a big sheet, for an export
const COLUMNS_LIMIT_MS = 20_000;

/**
 * Preview reads still waiting in the queue, by row count and sheet. Asking again for the same sheet
 * and rows before that read has started (a builder block, the panel's refresh and the inventory's
 * sample, all at once) shares it: it starts after both were asked, so it is as new as a read of
 * one's own. A read that has started is never shared (a refresh after a filter change gets a read
 * made after the change), and nothing is kept once read.
 */
const waiting = new Map<string, Promise<SheetData>>();

export function readSheetPreview(worksheet: Worksheet, maxRows: number): Promise<SheetData> {
  const key = `${maxRows}|${worksheet.name}`;
  const queued = waiting.get(key);
  // the shared read failed: this caller's own read, as it would have had (it may well succeed)
  if (queued) return queued.catch(() => readSheetPreview(worksheet, maxRows));
  const read: Promise<SheetData> = oneAtATime(`"${worksheet.name}"`, PREVIEW_LIMIT_MS, () => {
    if (waiting.get(key) === read) waiting.delete(key); // started: from now on, not shared
    return readPreviewNow(worksheet, maxRows);
  });
  waiting.set(key, read);
  return read;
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
  return oneAtATime(`every row of "${worksheet.name}"`, ALL_ROWS_LIMIT_MS, async () => {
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
  const info = await oneAtATime(`the columns of "${worksheet.name}"`, COLUMNS_LIMIT_MS, () => emptyColumns(worksheet));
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
