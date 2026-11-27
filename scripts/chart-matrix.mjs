// Dev check (5c-2..5): one PowerPoint deck, one Word document and one Excel workbook per chart
// setup that Office could object to, through the real export code, so each can be opened in the
// real application (scripts/chart-check.ps1).
// Every chart type and every mix of columns / lines / areas on one or two axes, with value
// labels on (few points) and off (many points), split and not split.
// Found by the 5c-2 Tableau test: a label position on an AREA series made PowerPoint refuse
// the file (G36); the sample decks had never combined labels with an area.
//
// Usage: npm run chart-matrix -- <tableau.csv> <outDir>      (CSV path without spaces)
//        then: powershell.exe -NoProfile -ExecutionPolicy Bypass -File scripts/chart-check.ps1 <outDir>\*.pptx <outDir>\*.docx <outDir>\*.xlsx
// The CSV must have the Phase 1 sample's columns (.Grp As Of Date, Currency Code, the three AGG(...) amounts).
import { execFileSync } from 'node:child_process';
import { mkdirSync, renameSync, rmSync } from 'node:fs';
import { join } from 'node:path';

const [csv, outDir] = process.argv.slice(2);
if (!csv || !outDir) throw new Error('Usage: npm run chart-matrix -- <tableau.csv> <outDir>');
mkdirSync(outDir, { recursive: true });

const A = 'AGG(Amount (densified))';
const B = 'AGG(Amount USD (densified))';
const C = 'AGG(Amount USD (chg from prior day))'; // has negatives
const D = '.Grp As Of Date';
const CASES = {
  '01-column-labels': `x=${D};grain=month;type=column;labels=1;series=${B}:column:left:last`,
  '02-bar-labels': `x=Currency Code;type=bar;labels=1;series=${B}:column:left:last`,
  '03-line-labels': `x=${D};grain=month;type=line;labels=1;series=${B}:line:left:last`,
  '04-area-labels': `x=${D};grain=month;type=area;labels=1;series=${B}:area:left:last`,
  '05-area-split-labels': `x=${D};grain=month;type=area;labels=1;split=Currency Code;series=${B}:area:left:last`,
  '06-combo-col-right-line-area': `x=${D};grain=month;type=combo;labels=1;series=${C}:column:right:sum|${A}:line:left:last|${B}:area:left:last`,
  '07-combo-area-col-right': `x=${D};grain=month;type=combo;labels=1;series=${B}:area:left:last|${C}:column:right:sum`,
  '08-combo-line-line-right': `x=${D};grain=month;type=combo;labels=1;series=${B}:line:left:last|${C}:line:right:sum`,
  '09-combo-area-area-right': `x=${D};grain=month;type=combo;labels=1;series=${B}:area:left:last|${C}:area:right:sum`,
  '10-combo-col-col-right': `x=${D};grain=month;type=combo;labels=1;series=${B}:column:left:last|${C}:column:right:sum`,
  '11-line-negatives-labels': `x=${D};grain=week;type=line;labels=1;series=${C}:line:left:sum`,
  '12-column-split-negatives': `x=${D};grain=month;type=column;labels=1;split=Currency Code;series=${C}:column:left:sum`,
  '13-daily-combo-labels-dropped': `x=${D};type=combo;labels=1;series=${B}:area:left:last|${C}:column:right:sum`,
  '14-daily-lines-split': `x=${D};type=line;split=Currency Code;series=${B}:line:left:last`,
  '15-combo-col-left-area-line-right': `x=${D};grain=month;type=combo;labels=1;series=${B}:column:left:last|${A}:area:right:last|${C}:line:right:sum`,
  '16-combo-split-area-col': `x=${D};grain=month;type=combo;labels=1;split=Currency Code;series=${B}:area:left:last|${C}:column:right:sum`,
  // 5c-5 small multiples: one chart per currency
  '17-panels-combo-same-scale': `x=${D};type=combo;panel=Currency Code;series=${A}:area:left:last|${C}:column:right:sum`,
  '18-panels-columns-own-scale-labels': `x=${D};grain=month;type=column;labels=1;panel=Currency Code;scale=own;series=${B}:column:left:last`,
  '19-panels-bars': `x=${D};grain=month;type=bar;labels=1;panel=Currency Code;series=${B}:column:left:last`,
  '20-panels-split-lines': `x=${D};grain=week;type=line;split=Type Code Description;panel=Currency Code;series=${B}:line:left:last`,
};

for (const [name, chart] of Object.entries(CASES)) {
  const dir = join(outDir, name);
  // chart only: one slide / one page / one tab per file, so Office opens all of them quickly
  execFileSync(process.execPath, ['.sample-build/render-pdf-sample.js', csv, dir, '1', 'A4', 'auto'], {
    env: { ...process.env, PP_PPTX: '1', PP_DOCX: '1', PP_XLSX: '1', PP_NEGATIVES: 'brackets', PP_CHART: `place=only;height=M;${chart}` },
    stdio: 'ignore',
  });
  for (const ext of ['pptx', 'docx', 'xlsx']) renameSync(join(dir, `sample.${ext}`), join(outDir, `${name}.${ext}`));
  rmSync(dir, { recursive: true, force: true });
  console.log(`${name}: .pptx .docx .xlsx`);
}
