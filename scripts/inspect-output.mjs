// Dev tool: print the first lines of a PixelPrint PDF and the header/first rows of its Excel file.
// Usage: node scripts/inspect-output.mjs <file.pdf|file.xlsx>
import { readFileSync } from 'node:fs';

const file = process.argv[2];
if (file.endsWith('.pdf')) {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const doc = await pdfjs.getDocument({ data: new Uint8Array(readFileSync(file)) }).promise;
  console.log('pages', doc.numPages);
  const page = await doc.getPage(1);
  const tc = await page.getTextContent();
  const lines = new Map();
  for (const it of tc.items) {
    const y = Math.round(it.transform[5]);
    lines.set(y, [...(lines.get(y) ?? []), it.str]);
  }
  [...lines.entries()].sort((a, b) => b[0] - a[0]).slice(0, 14).forEach(([, s]) => console.log(s.filter(Boolean).join(' | ')));
} else {
  const ExcelJS = (await import('exceljs')).default;
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  for (const ws of wb.worksheets) {
    console.log('== sheet', ws.name, 'rows', ws.rowCount);
    for (let r = 1; r <= Math.min(ws.rowCount, 9); r++) {
      const row = ws.getRow(r);
      const cells = [];
      row.eachCell({ includeEmpty: false }, (c) => cells.push(`${JSON.stringify(c.value instanceof Date ? c.value.toISOString().slice(0, 10) : c.value)}${c.numFmt ? ' [' + c.numFmt + ']' : ''}`));
      if (cells.length) console.log(r, cells.join(' | '));
    }
  }
}
