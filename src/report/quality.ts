import type { SheetData } from '../tableau/sheets';

// Roadmap Q1 (basic): catch empty or broken reports before they reach someone.
export interface QualityIssue {
  level: 'warn' | 'error';
  message: string;
}

const LARGE_PDF_ROWS = 20_000;
const LARGE_PPTX_ROWS = 600;
const LARGE_FORM_ROWS = 200;

/** Checks on the data, before any file is built (cheap and precise). */
export function checkBeforeRender(sheets: SheetData[], format: 'pdf' | 'xlsx' | 'docx' | 'pptx' | 'csv'): QualityIssue[] {
  const issues: QualityIssue[] = [];
  for (const s of sheets) {
    if (s.columns.length === 0 && !s.chart?.picture) issues.push({ level: 'warn', message: `"${s.sheet}" has no columns` });
    else if (s.rows.length === 0 && !s.chart?.picture) issues.push({ level: 'warn', message: `"${s.sheet}" has no rows for the current filters` });
    else {
      const emptyCols = s.columns.filter((_, i) => s.rows.every((r) => r[i]?.value === null)).map((c) => c.name);
      if (emptyCols.length > 0) issues.push({ level: 'warn', message: `"${s.sheet}": column(s) entirely empty: ${emptyCols.join(', ')}` });
    }
  }
  const rows = sheets.reduce((n, s) => n + s.rows.length, 0);
  if (format === 'pdf' && rows > LARGE_PDF_ROWS) {
    issues.push({ level: 'warn', message: `${rows.toLocaleString()} rows: the PDF will be very long (roughly ${Math.ceil(rows / 45).toLocaleString()} pages). Consider Excel` });
  }
  // Phase 5f: a Form layout prints one block per row; many rows make a very long report
  for (const sh of sheets) {
    if (format !== 'csv' && sh.layout?.form && sh.rows.length > LARGE_FORM_ROWS) {
      issues.push({ level: 'warn', message: `"${sh.sheet}": Form layout with ${sh.rows.length.toLocaleString()} records (one block each). Forms suit a few records (a summary, KPIs, one card per account); consider the Table layout` });
    }
  }
  // Phase 5e: a table split over slides gets long fast (≈ 20 rows per slide)
  if (format === 'pptx' && rows > LARGE_PPTX_ROWS) {
    issues.push({ level: 'warn', message: `${rows.toLocaleString()} rows: about ${Math.ceil(rows / 20).toLocaleString()} slides. PowerPoint suits summary tables (e.g. a crosstab); consider PDF or Excel` });
  }
  return issues;
}

/** Checks on the finished PDF: it must be a complete PDF file with at least one page. */
export async function checkPdf(blob: Blob, pageCount: number): Promise<QualityIssue[]> {
  const issues: QualityIssue[] = [];
  if (blob.size === 0) return [{ level: 'error', message: 'PDF is empty (0 bytes)' }];
  const head = await blob.slice(0, 5).text();
  const tail = await blob.slice(Math.max(0, blob.size - 1024)).text();
  if (head !== '%PDF-') issues.push({ level: 'error', message: 'File does not start like a PDF (corrupted)' });
  if (!tail.includes('%%EOF')) issues.push({ level: 'error', message: 'PDF has no end marker (truncated/corrupted)' });
  if (pageCount < 1) issues.push({ level: 'error', message: 'PDF has no pages' });
  return issues;
}
