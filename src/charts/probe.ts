import { downloadViaBlobLink, timestamp } from '../download';
import { errorText, log } from '../log';
import { normaliseTableauSvg } from './svg';

// Phase 5c probe ("Chart lab"): does Tableau's own chart engine (createVizImageAsync) work
// inside this Tableau, which spec shapes does it accept, and can the SVG it returns go into
// a PDF (pdfmake svg) and an Excel file (needs PNG → canvas)? Like Phase 0's download test:
// answer the unknowns in Tableau before building the feature.

interface ProbeCase {
  id: string;
  title: string;
  spec: () => object;
}

const CATEGORIES = [
  { Category: 'Furniture', Sales: 742000, Profit: 18400, Region: 'East' },
  { Category: 'Office Supplies', Sales: 719000, Profit: 122500, Region: 'West' },
  { Category: 'Technology', Sales: 836000, Profit: 145500, Region: 'East' },
];

function days(n: number): Array<{ Date: string; Balance: number; Change: number }> {
  const out = [];
  let balance = 50000;
  for (let i = 0; i < n; i++) {
    const d = new Date(Date.UTC(2024, 11, 1 + i));
    const change = Math.round(Math.sin(i / 3) * 4000 + (i % 7) * 300 - 900);
    balance += change;
    out.push({ Date: d.toISOString().slice(0, 10), Balance: balance, Change: change });
  }
  return out;
}

const CASES: ProbeCase[] = [
  {
    id: 'v1-bar',
    title: 'v1 bar (the API docs example)',
    spec: () => ({
      description: 'A simple bar chart with embedded data.',
      data: { values: CATEGORIES },
      mark: tableau.MarkType.Bar,
      encoding: {
        columns: { field: 'Category', type: tableau.VizImageEncodingType.Discrete },
        rows: { field: 'Sales', type: tableau.VizImageEncodingType.Continuous },
        sort: { field: 'Category', sortby: 'Sales', direction: tableau.VizImageSortDirectionType.Descending },
      },
    }),
  },
  {
    id: 'v2-bar',
    title: 'v2 bar, fixed size 640×300, title',
    spec: () => ({
      version: 2,
      data: { values: CATEGORIES },
      vizlayout: { title: 'Sales by category', size: { width: 640, height: 300 }, showrowsgridline: true },
      columns: [{ field: 'Category', type: tableau.VizImageEncodingType.Discrete }],
      rows: [{ field: 'Sales', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: { mark: tableau.MarkType.Bar },
    }),
  },
  {
    id: 'v2-line-dates',
    title: 'v2 line over 31 dates (ISO text)',
    spec: () => ({
      version: 2,
      data: { values: days(31) },
      vizlayout: { title: 'Balance, December', size: { width: 640, height: 260 } },
      columns: [{ field: 'Date', type: tableau.VizImageEncodingType.Discrete }],
      rows: [{ field: 'Balance', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: { mark: tableau.MarkType.Line },
    }),
  },
  {
    id: 'v2-line-366',
    title: 'v2 line, 366 points (speed/size)',
    spec: () => ({
      version: 2,
      data: { values: days(366) },
      vizlayout: { size: { width: 640, height: 260 } },
      columns: [{ field: 'Date', type: tableau.VizImageEncodingType.Discrete }],
      rows: [{ field: 'Balance', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: { mark: tableau.MarkType.Line },
    }),
  },
  {
    id: 'v2-combo',
    title: 'v2 combo: Change as bars + Balance as line (2 panes)',
    spec: () => ({
      version: 2,
      data: { values: days(31) },
      vizlayout: { title: 'Daily change and balance', size: { width: 640, height: 360 } },
      columns: [{ field: 'Date', type: tableau.VizImageEncodingType.Discrete }],
      rows: [
        { field: 'Change', type: tableau.VizImageEncodingType.Continuous },
        { field: 'Balance', type: tableau.VizImageEncodingType.Continuous },
      ],
      encodingaxis: 'rows',
      defaultencoding: { mark: tableau.MarkType.Bar },
      encodings: [{ mark: tableau.MarkType.Bar }, { mark: tableau.MarkType.Line }],
    }),
  },
  // --- round 2 (after the first probe): can a long date axis fit a fixed width? ---
  {
    id: 'r2-366-fixed',
    title: 'Round 2 · 366 days, size setting "fixed"',
    spec: () => ({
      version: 2,
      data: { values: days(366) },
      vizlayout: { size: { width: 640, height: 260, setting: tableau.VizImageSizeSettingType.Fixed } },
      columns: [{ field: 'Date', type: tableau.VizImageEncodingType.Discrete }],
      rows: [{ field: 'Balance', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: { mark: tableau.MarkType.Line },
    }),
  },
  {
    id: 'r2-366-continuous-text',
    title: 'Round 2 · 366 days, Date continuous (ISO text)',
    spec: () => ({
      version: 2,
      data: { values: days(366) },
      vizlayout: { size: { width: 640, height: 260 } },
      columns: [{ field: 'Date', type: tableau.VizImageEncodingType.Continuous }],
      rows: [{ field: 'Balance', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: { mark: tableau.MarkType.Line },
    }),
  },
  {
    id: 'r2-366-continuous-date',
    title: 'Round 2 · 366 days, Date continuous (JS Date objects)',
    spec: () => ({
      version: 2,
      data: { values: days(366).map((d) => ({ ...d, Date: new Date(`${d.Date}T00:00:00Z`) })) },
      vizlayout: { size: { width: 640, height: 260 } },
      columns: [{ field: 'Date', type: tableau.VizImageEncodingType.Continuous }],
      rows: [{ field: 'Balance', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: { mark: tableau.MarkType.Line },
    }),
  },
  {
    id: 'r2-366-index',
    title: 'Round 2 · 366 points, numeric day index continuous',
    spec: () => ({
      version: 2,
      data: { values: days(366).map((d, i) => ({ Day: i + 1, Balance: d.Balance })) },
      vizlayout: { size: { width: 640, height: 260 } },
      columns: [{ field: 'Day', type: tableau.VizImageEncodingType.Continuous }],
      rows: [{ field: 'Balance', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: { mark: tableau.MarkType.Line },
    }),
  },
  {
    id: 'r2-bar-fixed',
    title: 'Round 2 · 3 bars, size setting "fixed" 640×300 (does width hold?)',
    spec: () => ({
      version: 2,
      data: { values: CATEGORIES },
      vizlayout: { size: { width: 640, height: 300, setting: tableau.VizImageSizeSettingType.Fixed } },
      columns: [{ field: 'Category', type: tableau.VizImageEncodingType.Discrete }],
      rows: [{ field: 'Sales', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: { mark: tableau.MarkType.Bar },
    }),
  },
  {
    id: 'v2-color',
    title: 'v2 bar coloured by Region (tableau10 palette, legend)',
    spec: () => ({
      version: 2,
      data: { values: CATEGORIES },
      vizlayout: { size: { width: 640, height: 300 }, showcolorlegend: true },
      columns: [{ field: 'Category', type: tableau.VizImageEncodingType.Discrete }],
      rows: [{ field: 'Profit', type: tableau.VizImageEncodingType.Continuous }],
      defaultencoding: {
        mark: tableau.MarkType.Bar,
        color: { field: 'Region', type: tableau.VizImageEncodingType.Discrete, palette: { name: 'tableau10_10_0' } },
      },
    }),
  },
];

interface ProbeResult {
  id: string;
  title: string;
  ok: boolean;
  ms: number;
  svgChars?: number;
  error?: string;
  png?: { ok: boolean; width?: number; height?: number; error?: string };
  svg?: string;
  pngDataUrl?: string;
}

export async function runChartProbe(container: HTMLElement): Promise<void> {
  container.replaceChildren(Object.assign(document.createElement('p'), { className: 'hint', textContent: 'Running…' }));
  const env = tableau.extensions.environment;
  const results: ProbeResult[] = [];
  for (const c of CASES) {
    const started = performance.now();
    const r: ProbeResult = { id: c.id, title: c.title, ok: false, ms: 0 };
    try {
      const svg = await tableau.extensions.createVizImageAsync(c.spec());
      r.ms = Math.round(performance.now() - started);
      r.ok = typeof svg === 'string' && svg.includes('<svg');
      r.svgChars = svg?.length ?? 0;
      r.svg = svg;
      if (!r.ok) r.error = `Unexpected result: ${String(svg).slice(0, 120)}`;
    } catch (err) {
      r.ms = Math.round(performance.now() - started);
      r.error = errorText(err);
    }
    if (r.svg) r.png = await svgToPng(r.svg).then((p) => {
      r.pngDataUrl = p.dataUrl;
      return { ok: true, width: p.width, height: p.height };
    }, (err: unknown) => ({ ok: false, error: errorText(err) }));
    results.push(r);
    log(`Chart lab ${c.id}: ${r.ok ? `OK ${r.ms} ms, ${r.svgChars} chars, PNG ${r.png?.ok ? 'OK' : 'failed'}` : `FAILED ${r.error}`}`, r.ok ? 'ok' : 'error');
  }

  // On screen: each chart as returned by Tableau
  container.replaceChildren(
    ...results.map((r) => {
      const box = document.createElement('div');
      box.className = 'chart-probe';
      box.append(Object.assign(document.createElement('div'), { className: r.ok ? 'ok' : 'error', textContent: `${r.ok ? '✅' : '❌'} ${r.title} · ${r.ms} ms${r.error ? ` · ${r.error}` : ''}` }));
      if (r.svg) box.appendChild(Object.assign(document.createElement('img'), { src: `data:image/svg+xml;charset=utf-8,${encodeURIComponent(r.svg)}`, alt: r.title }));
      return box;
    }),
  );

  // Files: a probe PDF (each chart as vector SVG and as PNG) + a JSON log with the SVGs
  const stamp = timestamp();
  const report = {
    tool: 'PixelPrint chart lab (Phase 5c probe)',
    tableauVersion: env.tableauVersion,
    apiVersion: env.apiVersion,
    context: env.context,
    when: new Date().toISOString(),
    results: results.map(({ pngDataUrl: _p, ...rest }) => rest),
  };
  downloadViaBlobLink(JSON.stringify(report, null, 2), `PixelPrint chart lab ${stamp}.json`, 'application/json');
  try {
    const blob = await probePdf(results);
    downloadViaBlobLink(blob, `PixelPrint chart lab ${stamp}.pdf`, 'application/pdf');
    log('Chart lab PDF built', 'ok');
  } catch (err) {
    log(`Chart lab PDF failed: ${errorText(err)}`, 'error');
  }
}

/** SVG text → PNG data URL at 2× for print sharpness (Excel can't take SVG). */
async function svgToPng(svg: string): Promise<{ dataUrl: string; width: number; height: number }> {
  const img = new Image();
  img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
  await img.decode();
  const width = img.naturalWidth || 640;
  const height = img.naturalHeight || 300;
  const canvas = Object.assign(document.createElement('canvas'), { width: width * 2, height: height * 2 });
  const g = canvas.getContext('2d')!;
  g.fillStyle = '#FFFFFF';
  g.fillRect(0, 0, canvas.width, canvas.height);
  g.drawImage(img, 0, 0, canvas.width, canvas.height);
  return { dataUrl: canvas.toDataURL('image/png'), width, height };
}

async function probePdf(results: ProbeResult[]): Promise<Blob> {
  const [{ default: pdfMake }, { default: vfs }] = await Promise.all([import('pdfmake/build/pdfmake'), import('pdfmake/build/vfs_fonts')]);
  pdfMake.addVirtualFileSystem(vfs);
  const content: unknown[] = [{ text: 'PixelPrint chart lab (Phase 5c probe)', fontSize: 14, bold: true, margin: [0, 0, 0, 8] }];
  for (const r of results) {
    content.push({ text: `${r.ok ? 'OK' : 'FAILED'} · ${r.title} · ${r.ms} ms`, bold: true, margin: [0, 10, 0, 4], pageBreak: content.length > 1 ? 'before' : undefined });
    if (!r.svg) {
      content.push({ text: r.error ?? 'no SVG', color: '#C0392B' });
      continue;
    }
    content.push({ text: 'A · as vector SVG (normalised: px viewBox, Roboto)', fontSize: 8, color: '#7B8794' });
    content.push(await safeNode(() => ({ svg: normaliseTableauSvg(r.svg!).svg, fit: [480, 300] })));
    content.push({ text: 'B · as PNG (canvas, 2×)', fontSize: 8, color: '#7B8794', margin: [0, 8, 0, 0] });
    content.push(r.pngDataUrl ? { image: r.pngDataUrl, fit: [480, 300] } : { text: `PNG failed: ${r.png?.error ?? ''}`, color: '#C0392B' });
  }
  return pdfMake.createPdf({ content, defaultStyle: { font: 'Roboto', fontSize: 9 } } as never).getBlob();
}

/**
 * An SVG pdfmake can't parse must not sink the whole probe PDF: try it first in a small
 * document. Text goes first, as in a real report: with no font set yet, pdfmake's SVG text
 * crashes (round 1 finding).
 */
async function safeNode(make: () => unknown): Promise<unknown> {
  const node = make();
  try {
    const [{ default: pdfMake }] = await Promise.all([import('pdfmake/build/pdfmake')]);
    await pdfMake.createPdf({ content: [{ text: ' ' }, node] } as never).getBlob();
    return node;
  } catch (err) {
    return { text: `SVG not accepted by pdfmake: ${errorText(err)}`, color: '#C0392B' };
  }
}
