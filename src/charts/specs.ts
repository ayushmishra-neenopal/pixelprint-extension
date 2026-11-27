import type { Dashboard } from '@tableau/extensions-api-types';

// Phase 5c-1 diagnostics: what Tableau says about each sheet's design, saved as JSON.
// getVisualSpecificationAsync returns the pills on Rows/Columns and each Marks card with its
// mark type and encodings (no colours). Nobody documents what a DUAL-AXIS sheet returns, so
// this file decides how 5c-5 ("suggest a chart from the sheet") reads it. Read-only: it
// changes nothing in the workbook. ≈ Power BI: reading a visual's field wells.

export interface SpecsFile {
  json: string;
  sheets: number;
  failed: number;
}

export async function readSheetSpecs(db: Dashboard, env: { tableauVersion: string; apiVersion: string; context: string }): Promise<SpecsFile> {
  const sheets: unknown[] = [];
  let failed = 0;
  for (const w of db.worksheets) {
    const entry: Record<string, unknown> = { name: w.name };
    try {
      entry.visualSpecification = plain(await w.getVisualSpecificationAsync());
    } catch (err) {
      failed++;
      entry.visualSpecificationError = err instanceof Error ? err.message : String(err);
    }
    try {
      // the summary columns' field ids, to match the spec's fields against the data we read
      const cols = await w.getSummaryColumnsInfoAsync();
      entry.summaryColumns = cols.map((c) => ({ fieldName: c.fieldName, fieldId: c.fieldId, dataType: String(c.dataType) }));
    } catch (err) {
      entry.summaryColumnsError = err instanceof Error ? err.message : String(err);
    }
    sheets.push(entry);
  }
  const json = JSON.stringify(
    { tool: 'PixelPrint', what: 'getVisualSpecificationAsync for every sheet (Phase 5c-1)', generatedAt: new Date().toISOString(), dashboard: db.name, ...env, sheets },
    null,
    2,
  );
  return { json, sheets: sheets.length, failed };
}

/**
 * The API's objects as plain JSON: own enumerable data only, functions dropped, and
 * back-references (a field pointing at its data source, which lists the field) cut.
 */
function plain(value: unknown, seen = new WeakSet<object>(), depth = 0): unknown {
  if (value === null || typeof value !== 'object') return typeof value === 'function' ? undefined : value;
  if (value instanceof Date) return value.toISOString();
  if (seen.has(value) || depth > 8) return '[…]';
  seen.add(value);
  if (Array.isArray(value)) return value.map((v) => plain(v, seen, depth + 1));
  const out: Record<string, unknown> = {};
  // getters on the API's classes hold the interesting values: walk the prototype's too
  const keys = new Set<string>(Object.keys(value));
  let proto = Object.getPrototypeOf(value);
  while (proto && proto !== Object.prototype) {
    for (const [k, d] of Object.entries(Object.getOwnPropertyDescriptors(proto))) if (d.get && !k.startsWith('_')) keys.add(k);
    proto = Object.getPrototypeOf(proto);
  }
  for (const k of keys) {
    if (k.startsWith('_')) continue;
    try {
      const v = plain((value as Record<string, unknown>)[k], seen, depth + 1);
      if (v !== undefined) out[k] = v;
    } catch {
      // a getter that throws is skipped
    }
  }
  return out;
}
