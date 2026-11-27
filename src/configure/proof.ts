import { errorText, setStatus } from '../log';
import { downloadViaBlobLink, timestamp } from '../download';
import { safeFileName } from '../export/csv';
import { buildPdfOffThread } from '../export/pdfRunner';
import type { CellStyle } from '../report/conditional';
import { filtersForSheet, formatGenerated, REPORT_LOCALE, NO_FILTERS_TEXT, type ReportContext } from '../report/context';
import { LOGO_PNG_BASE64 } from '../report/logo';
import { buildFormModel, buildSheetModel, formLines, shareWidths, type FormModel, type ModelCell, type SheetModel } from '../report/model';
import { applyColumns, brandTextColor, contrastText, sheetTitle, templateFilters, templateParameters, type ReportTemplate } from '../report/template';
import { themeOf, type ReportTheme } from '../report/theme';
import { MARGIN, pageLayout, sheetChartRoom, type PageLayout } from '../report/page';
import { buildChartModel, buildSheetChart, chartOptionsFor, wantsChart, type SheetChart } from '../charts/model';
import { suggestFromSpec } from '../charts/suggest';
import { buildCrossTable, crossTableElement } from '../charts/crossTable';
import type { SheetData } from '../tableau/sheets';
import type { ConfigureRequest } from './protocol';

// Phase 6b: the Proof tab. An HTML drawing of the report's pages, built from the same
// models the exporters use (buildSheetModel / buildFormModel), the PDF's page geometry
// (points drawn as CSS px, then scaled to the desk) and the current, unsaved settings.
// It is a proof, not the file: the real PDF breaks pages, repeats headers and counts pages;
// "Download a sample PDF" builds the real thing from the same sample rows.

interface ProofInput {
  ctx: ReportContext;
  sheets: SheetData[];
}

/** The report context and the sample sheets, exactly as an export would prepare them. */
function proofInput(request: ConfigureRequest, tpl: ReportTemplate): ProofInput {
  const info = request.context ?? { filters: [], parameters: [], tableauVersion: '' };
  const ctx: ReportContext = {
    dashboard: request.inventory.dashboard,
    title: tpl.title.trim() || request.inventory.dashboard,
    subtitle: tpl.subtitle.trim(),
    footerText: tpl.footerText.trim(),
    templateRevision: tpl.revision,
    brandColor: tpl.branding.color,
    logo: tpl.branding.logo,
    negatives: tpl.negatives,
    negativeRed: !!tpl.negativeRed,
    coverPage: !!tpl.coverPage,
    coverNote: tpl.coverNote ?? '',
    contents: !!tpl.contents,
    contentsGroups: tpl.contentsGroups ?? true,
    watermark: tpl.watermark?.trim() ?? '',
    theme: tpl.theme ?? 'classic',
    zeroDash: !!tpl.zeroDash,
    accountingTotals: !!tpl.accountingTotals,
    generatedAt: new Date(),
    timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
    filters: templateFilters(tpl, info.filters),
    parameters: templateParameters(tpl, info.parameters),
    tableauVersion: info.tableauVersion,
  };
  const sheets = tpl.sheets
    .filter((s) => s.include && request.samples?.[s.name])
    .map((s) => {
      const data: SheetData = { ...applyColumns(request.samples![s.name], s), displayName: sheetTitle(tpl, s.name) };
      // 5c: the chart from the larger chart sample when there is one (40 rows would mislead)
      const sample = request.chartSamples?.[s.name] ?? request.samples![s.name];
      if (wantsChart(s) && s.chart!.source === 'tableau') data.chart = proofTableauVisual(s, sample, request, tpl);
      else if (wantsChart(s)) data.chart = buildSheetChart(sample, s, chartOptionsFor(tpl, s));
      return data;
    });
  return { ctx, sheets };
}

/**
 * "Tableau visual from the sheet" in the Proof: bars, lines and areas as the export rebuilds
 * them; any other visual is drawn by Tableau only when exporting (the dialog can't ask it).
 */
function proofTableauVisual(s: ReportTemplate['sheets'][number], sample: SheetData, request: ConfigureRequest, tpl: ReportTemplate): SheetChart {
  const chart = s.chart!;
  const placement = chart.placement as SheetChart['placement']; // wantsChart: never 'none'
  const spec = request.specs?.[s.name];
  const found = spec && suggestFromSpec(spec, sample.columns, sample, { strict: true });
  if (found) {
    const built = buildChartModel(sample, { ...found.chart, placement, height: chart.height, title: chart.title, legend: chart.legend, labels: chart.labels }, chartOptionsFor(tpl, s));
    if ('model' in built) return { placement, model: built.model, fromTableau: true };
  }
  const table = spec && buildCrossTable(spec, sample, chart.title?.trim() || s.title?.trim() || s.name);
  if (table) return { placement, table };
  return { placement, problem: "Tableau visual from the sheet: Tableau draws it when you export (a picture in PowerPoint, Word and Excel), so it isn't shown here" };
}

// ---------- the Proof tab ----------

interface ProofPage {
  key: string;
  label: string;
  number: number; // page number in the report (estimated after the first sheet)
  kind: 'cover' | 'contents' | 'sheet';
  sheet?: SheetData;
}

let selected = ''; // page key, kept while the dialog is open
const redraws = new WeakMap<HTMLElement, () => void>(); // per preview area (the wizard shows the proof on several steps)
const observed = new WeakSet<HTMLElement>();

/** The page shown now: "cover", "contents" or "sheet:<worksheet name>". */
export const proofSelection = (): string => selected;

/**
 * Draw the report's pages into `desk`, with a page list in `nav`. `opts.select` shows that page
 * (e.g. "sheet:Sales"); `opts.onSelect` hears which page the user picked.
 */
export function renderProof(desk: HTMLElement, nav: HTMLElement, request: ConfigureRequest, tpl: ReportTemplate, opts: { select?: string; onSelect?: (key: string) => void } = {}): void {
  if (opts.select) selected = opts.select;
  if (!request.samples) {
    nav.replaceChildren();
    desk.replaceChildren(emptyState('No sample rows to show', 'Open Configure from the extension panel inside Tableau to see your report here.'));
    return;
  }
  const { ctx, sheets } = proofInput(request, tpl);
  if (sheets.length === 0) {
    nav.replaceChildren();
    desk.replaceChildren(emptyState('No sheets in the report', 'Tick at least one sheet on the Sheets and columns tab.'));
    return;
  }

  const layout = pageLayout(tpl.pdf, sheets);
  const W = layout.width;
  const H = layout.height;
  const theme = themeOf(ctx.theme);

  // Page list. Sheets after the first start where the previous one is estimated to end.
  const pages: ProofPage[] = [];
  let n = 1;
  if (ctx.coverPage) pages.push({ key: 'cover', label: 'Cover', number: n++, kind: 'cover' });
  if (ctx.contents) pages.push({ key: 'contents', label: 'Contents', number: n++, kind: 'contents' });
  for (const s of sheets) {
    pages.push({ key: `sheet:${s.sheet}`, label: s.displayName ?? s.sheet, number: n, kind: 'sheet', sheet: s });
    n += estimatePages(s, ctx, theme, H);
  }
  if (!pages.some((p) => p.key === selected)) selected = pages.find((p) => p.kind === 'sheet')!.key;
  const firstReportPage = 1 + (ctx.coverPage ? 1 : 0) + (ctx.contents ? 1 : 0);

  const buttons = pages.map((p) => {
    const b = Object.assign(document.createElement('button'), { type: 'button', className: 'small' });
    b.append(
      Object.assign(document.createElement('span'), { textContent: p.label }),
      Object.assign(document.createElement('span'), { className: 'proof-page-no', textContent: `p. ${p.number}` }),
    );
    b.setAttribute('aria-pressed', String(p.key === selected));
    b.addEventListener('click', () => {
      selected = p.key;
      buttons.forEach((x, i) => x.setAttribute('aria-pressed', String(pages[i].key === selected)));
      draw();
      opts.onSelect?.(p.key);
    });
    return b;
  });
  nav.replaceChildren(...buttons);

  const draw = () => {
    const page = pages.find((p) => p.key === selected) ?? pages[0];
    const avail = Math.max(200, desk.clientWidth - 40);
    const scale = Math.min(1.35, avail / W);
    desk.replaceChildren(paper(page, pages, ctx, theme, layout, scale, firstReportPage));
  };
  redraws.set(desk, draw);
  draw();
  if (!observed.has(desk) && 'ResizeObserver' in window) {
    observed.add(desk);
    let lastWidth = desk.clientWidth;
    new ResizeObserver(() => {
      if (Math.abs(desk.clientWidth - lastWidth) < 8 || desk.clientWidth === 0) return;
      lastWidth = desk.clientWidth;
      redraws.get(desk)?.();
    }).observe(desk);
  }
}

/** The real PDF from the sample rows, so the author can check the file itself. */
export async function downloadSamplePdf(request: ConfigureRequest, tpl: ReportTemplate, button: HTMLButtonElement): Promise<void> {
  if (!request.samples) {
    setStatus('No sample rows: open Configure from the panel inside Tableau', 'warn');
    return;
  }
  const { ctx, sheets } = proofInput(request, tpl);
  if (sheets.length === 0) {
    setStatus('Tick at least one sheet first', 'warn');
    return;
  }
  button.disabled = true;
  setStatus('Building the sample PDF…', 'busy');
  try {
    // 5c: charts are drawn here, at the page's width, as the panel's export does
    if (sheets.some((s) => s.chart?.model)) {
      const { renderSheetCharts } = await import('../charts/render');
      const layout = pageLayout(tpl.pdf, sheets);
      renderSheetCharts(sheets, layout.usableWidth, (name) => sheetChartRoom(layout, ctx, name));
    }
    const { blob, pageCount } = await buildPdfOffThread(ctx, sheets, tpl.pdf);
    downloadViaBlobLink(blob, `${safeFileName(ctx.title)} sample ${timestamp()}.pdf`, 'application/pdf');
    setStatus(`Sample PDF ready: ${pageCount} page${pageCount === 1 ? '' : 's'}. Look in your downloads`, 'ok');
  } catch (err) {
    setStatus(`The sample PDF stopped: ${errorText(err)}`, 'error');
  } finally {
    button.disabled = false;
  }
}

// ---------- one page of paper ----------

function paper(page: ProofPage, pages: ProofPage[], ctx: ReportContext, theme: ReportTheme, layout: PageLayout, scale: number, firstReportPage: number): HTMLElement {
  const W = layout.width;
  const H = layout.height;
  const brand = ctx.brandColor;
  const sheet = el('div', 'paper');
  sheet.style.width = `${Math.round(W * scale)}px`;
  sheet.style.height = `${Math.round(H * scale)}px`;
  sheet.setAttribute('role', 'img');
  sheet.setAttribute('aria-label', `Proof of ${page.label}, page ${page.number}`);

  const inner = el('div', `pp-inner${theme.headerFill ? ' head-fill' : ''}${theme.bandFill ? ' band-fill' : ''} lines-${theme.rowLines}`);
  inner.style.width = `${W}px`;
  inner.style.height = `${H}px`;
  inner.style.transform = `scale(${scale})`;
  const vars: Record<string, string> = {
    '--pp-brand': brand,
    '--pp-brand-ink': contrastText(brand), // text on a brand fill
    '--pp-brand-text': brandTextColor(brand), // brand-coloured text on white, as the exporters
    '--pp-tint88': tint(brand, 0.88),
    '--pp-tint93': tint(brand, 0.93),
    '--pp-pad': `${theme.padY}px`,
  };
  for (const [k, v] of Object.entries(vars)) inner.style.setProperty(k, v);
  sheet.appendChild(inner);

  const generated = formatGenerated(ctx);
  const logoSrc = ctx.logo || `data:image/png;base64,${LOGO_PNG_BASE64}`;

  if (page.kind !== 'cover' || !ctx.coverPage) {
    const head = el('div', 'pp-head');
    head.style.left = `${MARGIN.left}px`;
    head.style.right = `${MARGIN.right}px`;
    head.append(
      img(logoSrc, ctx.logo ? 'logo' : 'mark'),
      el('span', 't', ctx.title),
      el('span', 'c', page.number > firstReportPage ? 'continued' : ''),
    );
    const foot = el('div', 'pp-foot');
    foot.style.left = `${MARGIN.left}px`;
    foot.style.right = `${MARGIN.right}px`;
    foot.style.top = `${H - MARGIN.bottom + 14}px`;
    foot.append(el('span', '', [ctx.footerText.trim(), `Generated ${generated}`, 'PixelPrint'].filter(Boolean).join(' · ')), el('span', 'n', `Page ${page.number}`));
    inner.append(head, foot);
  }

  const body = el('div', 'pp-body');
  body.style.cssText = `left:${MARGIN.left}px;right:${MARGIN.right}px;top:${MARGIN.top}px;bottom:${MARGIN.bottom}px`;
  const usable = W - MARGIN.left - MARGIN.right;
  if (page.kind === 'cover') body.append(...coverPage(ctx, generated, logoSrc));
  else if (page.kind === 'contents') body.append(...contentsPage(ctx, pages));
  else body.append(...sheetPage(ctx, page.sheet!, generated, usable, layout));
  inner.appendChild(body);

  // 5d watermark: on every page, in the brand colour, very faint
  if (ctx.watermark) {
    const wm = el('div', 'pp-watermark');
    const span = el('span', '', ctx.watermark);
    span.style.color = brand;
    // pdfmake: along the diagonal, at the largest size whose rotated box still fits the page
    const angle = Math.atan2(H, W);
    const perPx = textWidth(ctx.watermark) / 100; // text width per 1 px of font size
    const cos = Math.cos(angle);
    const sin = Math.sin(angle);
    const lh = 1.17;
    span.style.fontSize = `${Math.min(W / (perPx * cos + lh * sin), H / (perPx * sin + lh * cos))}px`;
    span.style.lineHeight = String(lh);
    span.style.transform = `rotate(${(-angle * 180) / Math.PI}deg)`;
    wm.appendChild(span);
    inner.appendChild(wm);
  }
  return sheet;
}

function coverPage(ctx: ReportContext, generated: string, logoSrc: string): HTMLElement[] {
  const note = (ctx.coverNote ?? '').trim();
  return [
    el('div', 'pp-cover-bar'),
    img(logoSrc, ctx.logo ? 'cover-logo' : 'cover-mark'),
    el('div', 'pp-cover-title', ctx.title),
    ...(ctx.subtitle ? [el('div', 'pp-cover-sub', ctx.subtitle)] : []),
    ...(note ? [el('div', 'pp-cover-note', note)] : []),
    el('div', 'pp-cover-rule'),
    el('div', 'pp-meta big', `Generated ${generated}`),
    el('div', 'pp-meta big', 'PixelPrint'),
  ];
}

function contentsPage(ctx: ReportContext, pages: ProofPage[]): HTMLElement[] {
  const list = el('div', 'pp-toc');
  for (const p of pages.filter((x) => x.kind === 'sheet')) {
    list.appendChild(tocLine(p.label, p.number, true));
    const s = p.sheet!;
    if (!(ctx.contentsGroups ?? true)) continue;
    const grouped = s.columns.some((c) => c.group);
    if (!grouped) continue;
    const groups = s.layout?.form ? buildFormModel(s, ctx).groups.map((g) => g.band?.value ?? '') : buildSheetModel(s, ctx).groups.map((g) => g.band?.value ?? '');
    for (const g of groups) list.appendChild(tocLine(g, p.number, false));
    if (!s.isComplete) list.appendChild(el('div', 'pp-toc-more', 'and the groups in the rest of the rows'));
  }
  return [el('div', 'pp-title toc', 'Contents'), list];
}

function tocLine(text: string, page: number, bold: boolean): HTMLElement {
  const line = el('div', bold ? 'pp-toc-line' : 'pp-toc-line sub');
  line.append(el('span', '', text), el('span', 'n', String(page)));
  return line;
}

function sheetPage(ctx: ReportContext, data: SheetData, generated: string, usable: number, layout: PageLayout): HTMLElement[] {
  const out: HTMLElement[] = [el('div', 'pp-title', ctx.title)];
  if (ctx.subtitle) out.push(el('div', 'pp-sub', ctx.subtitle));
  out.push(el('div', 'pp-sheet', data.displayName ?? data.sheet));
  out.push(el('div', 'pp-meta', `Generated ${generated} · ${data.totalRows.toLocaleString(REPORT_LOCALE)} rows`));
  out.push(
    keyValues(
      'Filters applied',
      filtersForSheet(ctx, data.sheet).map((f) => [f.field.replace(/^\.+/, ''), f.description, f.isAll]),
      NO_FILTERS_TEXT,
    ),
  );
  if (ctx.parameters.length) out.push(keyValues('Parameters', ctx.parameters.map((p) => [p.name, p.value, false]), ''));
  out.push(el('div', 'pp-gap'));
  const content: HTMLElement[] = [];
  if (data.columns.length === 0) content.push(el('div', 'pp-meta', 'This sheet has no columns.'));
  else if (data.layout?.form) content.push(...formBlocks(buildFormModel(data, ctx), usable));
  else content.push(...tables(buildSheetModel(data, ctx), ctx, data, usable));
  // 5c: the chart where the PDF puts it (above / below the table, or alone)
  const c = data.chart;
  if (!c) out.push(...content);
  else if (!c.model && c.table) {
    // "Tableau visual from the sheet": a text / highlight table
    const box = el('div', 'pp-chart');
    box.append(el('div', 'pp-chart-title', c.table.title), crossTableElement(c.table, 10), ...c.table.notes.map((n) => el('div', 'pp-meta pp-note', n)));
    if (c.placement === 'only') out.push(box);
    else if (c.placement === 'below') out.push(...content, box);
    else out.push(box, ...content);
  } else if (!c.model) out.push(el('div', 'pp-meta pp-chart-problem', `Chart not drawn: ${c.problem ?? 'it could not be built'}`), ...content);
  else if (c.placement === 'only') out.push(proofChart(c, usable, sheetChartRoom(layout, ctx, data.sheet)));
  else if (c.placement === 'below') out.push(...content, proofChart(c, usable));
  else out.push(proofChart(c, usable, sheetChartRoom(layout, ctx, data.sheet)), ...content);
  return out;
}

/** 5c: title, caption, the chart drawn as the PDF draws it (points as px), notes. */
function proofChart(chart: SheetChart, usable: number, room?: number): HTMLElement {
  const m = chart.model!;
  const box = el('div', 'pp-chart');
  const img = Object.assign(document.createElement('img'), { alt: `Chart: ${m.title}` });
  box.append(el('div', 'pp-chart-title', m.title), ...(m.caption ? [el('div', 'pp-meta', m.caption)] : []), img, ...m.notes.map((n) => el('div', 'pp-meta pp-note', n)));
  void import('../charts/render').then(({ chartSvg, svgDataUrl, PDF_CHART_FONT_SIZE, firstPageChartHeight }) => {
    const r = chartSvg(m, { width: usable, fontSize: PDF_CHART_FONT_SIZE, maxHeight: room === undefined ? undefined : firstPageChartHeight(m, room) });
    img.width = r.width;
    img.height = r.height;
    img.src = svgDataUrl(r.svg);
  });
  return box;
}

function keyValues(heading: string, rows: Array<[string, string, boolean]>, emptyText: string): HTMLElement {
  const wrap = el('div', 'pp-kv-block');
  wrap.appendChild(el('div', 'pp-bh', heading));
  if (rows.length === 0) {
    wrap.appendChild(el('div', 'pp-meta', emptyText));
    return wrap;
  }
  const t = el('table', 'pp-kv');
  for (const [k, v, muted] of rows) {
    const tr = el('tr', '');
    tr.append(el('td', 'k', k), el('td', muted ? 'muted' : '', v));
    t.appendChild(tr);
  }
  wrap.appendChild(t);
  return wrap;
}

/** Tables as the PDF draws them (5a groups, 5b colours, 6e theme). Cut off at the page bottom. */
function tables(m: SheetModel, ctx: ReportContext, data: SheetData, usable: number): HTMLElement[] {
  const fontSize = m.headers.length > 10 ? 6.5 : m.headers.length > 6 ? 7.5 : 8.5;
  const theme = themeOf(ctx.theme);
  // as the PDF: numbers and dates never wrap (model columns = data columns minus the group one)
  const dates = data.columns.filter((c) => !c.group).map((c) => c.dataType === 'date' || c.dataType === 'date-time');
  // widths shared by content length (as Word/PowerPoint do; close to the PDF's), same for every group
  const widths = shareWidths(m, usable, 30);
  const make = () => {
    const t = el('table', 'pp-table');
    t.style.fontSize = `${fontSize}px`;
    const cols = el('colgroup', '');
    for (const w of widths) {
      const c = el('col', '');
      c.style.width = `${w}px`;
      cols.appendChild(c);
    }
    t.appendChild(cols);
    return t;
  };
  const headerRow = () => {
    const tr = el('tr', 'h');
    m.headers.forEach((h, i) => tr.appendChild(el('th', m.numeric[i] ? 'num' : '', h)));
    return tr;
  };
  const row = (cells: ModelCell[], cls: string) => {
    const tr = el('tr', cls);
    cells.forEach((c, i) => {
      const td = el('td', c.align === 'right' ? 'num' : dates[i] ? 'nw' : '', c.text);
      look(td, c.style);
      if (c.doubleUnderline) td.classList.add('dbl'); // 6f accounting totals
      tr.appendChild(td);
    });
    return tr;
  };
  if (m.rowCount === 0) {
    const t = make();
    t.appendChild(headerRow());
    const tr = el('tr', '');
    const td = el('td', 'pp-none', 'No data for the current filters');
    td.colSpan = m.headers.length;
    tr.appendChild(td);
    t.appendChild(tr);
    return [t];
  }
  const out: HTMLElement[] = [];
  for (const g of m.groups) {
    const t = make();
    if (g.band) {
      const tr = el('tr', 'band');
      const td = el('td', '');
      td.colSpan = m.headers.length;
      td.style.fontSize = `${fontSize + 1}px`;
      td.append(el('span', 'muted', `${g.band.label}: `), el('b', '', g.band.value), el('span', 'muted', `  ·  ${g.band.rows.toLocaleString(REPORT_LOCALE)} rows`));
      tr.appendChild(td);
      t.appendChild(tr);
    }
    t.appendChild(headerRow());
    g.rows.forEach((r, i) => t.appendChild(row(r, theme.zebra && i % 2 === 1 ? 'z' : '')));
    if (g.total) t.appendChild(row(g.total, 'total'));
    out.push(t);
  }
  if (m.grand) {
    if (m.groups.some((g) => g.band)) {
      const t = make();
      t.appendChild(row(m.grand, 'total'));
      out.push(t);
    } else {
      out[out.length - 1].appendChild(row(m.grand, 'total'));
    }
  }
  return out;
}

/** 5f Form layout: a block per record, label/value pairs `perLine` to a line. */
function formBlocks(m: FormModel, usable: number): HTMLElement[] {
  if (m.recordCount === 0) return [el('div', 'pp-none', 'No data for the current filters')];
  const pairW = (usable - m.perLine * 2 * 8) / m.perLine;
  const longestLabel = Math.max(6, ...m.groups.flatMap((g) => g.records.flatMap((r) => r.fields.map((f) => f.label.length))));
  const labelW = Math.min(pairW * 0.5, Math.max(pairW * 0.25, longestLabel * 8 * 0.55 + 4));
  const out: HTMLElement[] = [];
  for (const g of m.groups) {
    if (g.band) {
      const band = el('div', 'pp-form-band');
      band.append(el('span', 'muted', `${g.band.label}: `), el('b', '', g.band.value), el('span', 'muted', `  ·  ${g.band.rows.toLocaleString(REPORT_LOCALE)} records`));
      out.push(band);
    }
    for (const r of g.records) {
      const card = el('div', 'pp-card');
      if (r.title !== undefined) {
        const t = el('div', 'rt', r.title);
        if (r.titleStyle?.color) t.style.color = r.titleStyle.color;
        if (r.titleStyle?.fill) t.style.background = r.titleStyle.fill;
        card.appendChild(t);
      }
      const table = el('table', '');
      const cols = el('colgroup', '');
      for (let i = 0; i < m.perLine; i++) {
        const a = el('col', '');
        a.style.width = `${labelW + 8}px`;
        const b = el('col', '');
        b.style.width = `${pairW - labelW + 8}px`;
        cols.append(a, b);
      }
      table.appendChild(cols);
      for (const line of formLines(r.fields, m.perLine)) {
        const tr = el('tr', '');
        if (r.titleStyle?.fill) tr.style.background = r.titleStyle.fill;
        for (const f of line) {
          const v = el('td', 'v', f.text || ' ');
          look(v, f.style);
          tr.append(el('td', 'l', f.label), v);
        }
        for (let i = line.length; i < m.perLine; i++) tr.append(el('td', ''), el('td', ''));
        table.appendChild(tr);
      }
      card.appendChild(table);
      out.push(card);
    }
  }
  return out;
}

/** Rough page count of one sheet, for page numbers in the list and on the contents page. */
function estimatePages(s: SheetData, ctx: ReportContext, theme: ReportTheme, H: number): number {
  const bodyH = H - MARGIN.top - MARGIN.bottom;
  // 5c: a chart alone fits its first page (it shrinks to fit); one above the table takes room there
  if (s.chart?.model && s.chart.placement === 'only') return 1;
  const chartH = s.chart?.model && s.chart.placement === 'above' ? s.chart.model.height + 60 : 0;
  const firstH = Math.max(40, bodyH - 120 - (ctx.parameters.length + filtersForSheet(ctx, s.sheet).length) * 12 - chartH);
  if (s.layout?.form) {
    const m = buildFormModel(s, ctx);
    const sampleRecords = Math.max(1, m.groups.reduce((a, g) => a + g.records.length, 0));
    const perRecord = m.groups.flatMap((g) => g.records).reduce((a, r) => a + 24 + Math.ceil(r.fields.length / m.perLine) * 13, 0) / sampleRecords;
    if (m.pageBreak) return Math.max(1, s.totalRows);
    return Math.max(1, 1 + Math.ceil(Math.max(0, s.totalRows * perRecord - firstH) / bodyH));
  }
  const cols = s.columns.filter((c) => !c.group).length;
  const fontSize = cols > 10 ? 6.5 : cols > 6 ? 7.5 : 8.5;
  const rowH = fontSize * 1.17 + 2 * theme.padY + 0.5;
  const sampleGroups = new Set(s.rows.map((r) => r[s.columns.findIndex((c) => c.group)]?.text)).size;
  const extraRows = s.columns.some((c) => c.group) ? (sampleGroups * 3 * s.totalRows) / Math.max(1, s.rows.length) : 1;
  const needed = (s.totalRows + extraRows) * rowH;
  if (needed <= firstH) return 1;
  return 1 + Math.ceil((needed - firstH) / (bodyH - rowH * 2));
}

// ---------- helpers ----------

let measure: CanvasRenderingContext2D | null | undefined;

/** Width of bold text at 100 px, in the paper's font (watermark sizing). */
function textWidth(text: string): number {
  measure ??= document.createElement('canvas').getContext('2d');
  if (!measure) return text.length * 65;
  measure.font = "700 100px Roboto, 'Segoe UI', system-ui, sans-serif";
  return measure.measureText(text).width;
}

function look(cell: HTMLElement, s: CellStyle | undefined): void {
  if (!s) return;
  if (s.color) cell.style.color = s.color;
  if (s.fill) cell.style.background = s.fill;
  if (s.bold) cell.style.fontWeight = '700';
}

function emptyState(title: string, text: string): HTMLElement {
  const box = el('div', 'empty');
  box.append(el('b', '', title), el('p', '', text));
  return box;
}

function img(src: string, cls: string): HTMLImageElement {
  return Object.assign(document.createElement('img'), { src, className: cls, alt: '' });
}

function el<K extends keyof HTMLElementTagNameMap>(tag: K, className: string, text?: string): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

/** Mix a #RRGGBB colour with white (amount 0..1 of white), as the PDF does. */
function tint(hex: string, amount: number): string {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex);
  if (!m) return '#F5F7FA';
  return '#' + m.slice(1).map((h) => Math.round(parseInt(h, 16) + (255 - parseInt(h, 16)) * amount).toString(16).padStart(2, '0')).join('');
}
