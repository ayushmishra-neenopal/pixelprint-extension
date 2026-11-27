import { cleanColumnName } from '../report/columns';
import type { SheetData } from '../tableau/sheets';

// UTF-8 BOM so Excel opens ₹, €, accents etc. correctly when double-clicking the file.
const BOM = '﻿';

export function sheetToCsv(data: SheetData): string {
  const header = data.columns.map((c) => cell(c.label ?? cleanColumnName(c.name))).join(',');
  const body = data.rows.map((row) => row.map((c) => cell(c.text)).join(','));
  return BOM + [header, ...body].join('\r\n') + '\r\n';
}

/**
 * CSV from the Export menu (6a): one ticked sheet → one .csv; several → one .zip holding a
 * .csv per sheet, in report order (a single download, since some hosts block a burst of them).
 */
export async function buildCsvExport(sheets: SheetData[]): Promise<{ blob: Blob; zip: boolean }> {
  if (sheets.length === 1) return { blob: new Blob([sheetToCsv(sheets[0])], { type: 'text/csv' }), zip: false };
  const { default: JSZip } = await import('jszip');
  const zip = new JSZip();
  const used = new Set<string>();
  for (const s of sheets) {
    const base = safeFileName(s.displayName ?? s.sheet);
    let name = base;
    for (let n = 2; used.has(name.toLowerCase()); n++) name = `${base} (${n})`;
    used.add(name.toLowerCase());
    zip.file(`${name}.csv`, sheetToCsv(s));
  }
  const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/zip' });
  return { blob, zip: true };
}

function cell(value: string): string {
  return /[",\r\n]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
}

export function safeFileName(name: string): string {
  return name.replace(/[\\/:*?"<>|]+/g, '_').trim() || 'export';
}
