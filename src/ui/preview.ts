// Live previews of a sheet: its rows as a table, and its chart (PixelPrint's or the Tableau
// visual) as a picture. Used by the export panel and by the report builder's blocks.

import type { SheetChart } from '../charts/model';
import { errorText, log } from '../log';
import { cleanColumnName } from '../report/columns';
import { cellStyle, rowStyle } from '../report/conditional';
import type { SheetData } from '../tableau/sheets';
import { gridWidths, type TableGrid } from '../export/placedTable';
import { fitHeader, fitText } from '../export/placed';
import { TABLE_FONTS, tableLook } from '../report/tableStyle';
import { themeOf } from '../report/theme';
import type { ReportThemeId } from '../report/theme';
import { brandTextColor } from '../report/template';

/**
 * Chart pictures already drawn, by model and size. The builder keeps a block's model until its data,
 * settings or filters change (then it makes a new one), so redrawing its pages (zoom, borders, a block
 * added) draws the same model at the same size again: the same picture.
 */
const drawnCharts = new WeakMap<object, Map<string, string>>();
/** Sizes kept per model (a long session of resizing doesn't pile up pictures). */
const DRAWN_SIZES = 8;

/**
 * 5c: the sheet's chart in the panel, drawn at the panel's width with the same model as the
 * PDF. The chart library loads on first use.
 */
export function chartPreview(chart: SheetChart, size: { width?: number; maxHeight?: number; fontSize?: number } = {}): HTMLElement {
  const figure = document.createElement('figure');
  figure.className = 'preview-chart';
  if (!chart.model && chart.table) {
    // "Tableau visual from the sheet": a text / highlight table
    const t = chart.table;
    const caption = document.createElement('figcaption');
    caption.append(Object.assign(document.createElement('b'), { textContent: t.title }));
    figure.append(caption);
    void import('../charts/crossTable').then(({ crossTableElement }) => figure.append(crossTableElement(t), ...t.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n }))));
    return figure;
  }
  if (!chart.model && chart.picture) {
    // "Tableau visual from the sheet": Tableau's own drawing
    const p = chart.picture;
    const caption = document.createElement('figcaption');
    caption.append(Object.assign(document.createElement('b'), { textContent: p.title }));
    const src = p.captured && p.png ? `data:image/png;base64,${p.png.base64}` : `data:image/svg+xml;charset=utf-8,${encodeURIComponent(p.svg)}`;
    const img = Object.assign(document.createElement('img'), { alt: `Chart: ${p.title}`, src });
    img.style.maxWidth = '100%';
    figure.append(caption, img, ...p.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n })));
    return figure;
  }
  if (!chart.model) {
    figure.appendChild(Object.assign(document.createElement('p'), { className: 'hint warn', textContent: `Chart not drawn: ${chart.problem ?? 'it could not be built'}. The PDF prints the table instead.` }));
    return figure;
  }
  const m = chart.model;
  const caption = document.createElement('figcaption');
  caption.append(Object.assign(document.createElement('b'), { textContent: m.title }));
  if (m.caption) caption.append(Object.assign(document.createElement('small'), { textContent: m.caption }));
  const img = Object.assign(document.createElement('img'), { alt: `Chart: ${m.title}` });
  figure.append(caption, img, ...m.notes.map((n) => Object.assign(document.createElement('p'), { className: 'hint', textContent: n })));
  void import('../charts/render')
    .then(({ chartSvg, svgDataUrl }) => {
      // by now the figure is on the page and has a width
      const width = size.width ?? Math.max(280, Math.min(900, figure.clientWidth || 480));
      const fontSize = size.fontSize ?? 11;
      // panels (5c-5) keep their own height: the preview scrolls
      const maxHeight = size.maxHeight ?? (m.panels ? undefined : Math.round(m.height * 1.1));
      const key = `${width}|${fontSize}|${maxHeight}`;
      let made = drawnCharts.get(m);
      let url = made?.get(key);
      if (url === undefined) {
        url = svgDataUrl(chartSvg(m, { width, fontSize, maxHeight }).svg);
        if (!made) drawnCharts.set(m, (made = new Map()));
        made.set(key, url);
        if (made.size > DRAWN_SIZES) made.delete(made.keys().next().value!); // the oldest size goes
      }
      img.src = url;
    })
    .catch((err: unknown) => {
      log(`Chart preview failed: ${errorText(err)}`, 'error');
      img.replaceWith(Object.assign(document.createElement('p'), { className: 'hint warn', textContent: "The chart preview couldn't be drawn (Details has the log)." }));
    });
  return figure;
}

export function tablePreview(data: SheetData, negativeRed = false): HTMLElement {
  const wrap = document.createElement('div');
  wrap.className = 'table-wrap';
  const table = document.createElement('table');
  table.className = 'preview';
  const thead = table.createTHead().insertRow();
  for (const c of data.columns) {
    const th = document.createElement('th');
    th.textContent = c.label ?? cleanColumnName(c.name);
    th.title = `Tableau field: ${c.name} (${c.dataType})`;
    thead.appendChild(th);
  }
  const tbody = table.createTBody();
  for (const r of data.rows) {
    const tr = tbody.insertRow();
    const rs = rowStyle(data.columns, r); // 5b: same rules as the PDF/Excel
    r.forEach((cell, i) => {
      const td = tr.insertCell();
      td.textContent = cell.text;
      if (typeof cell.value === 'number') td.className = 'num';
      const s = cellStyle(data.columns[i], cell, rs, negativeRed);
      if (s?.color) td.style.color = s.color;
      if (s?.fill) td.style.background = s.fill;
      if (s?.bold) td.style.fontWeight = '600';
    });
  }
  wrap.appendChild(table);
  return wrap;
}


/** A colour lightened toward white (0 = as is, 1 = white). */
function tintCss(color: string, amount: number): string {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color);
  if (!m) return '#F5F7FA';
  return '#' + m.slice(1).map((x) => Math.round(parseInt(x, 16) + (255 - parseInt(x, 16)) * amount).toString(16).padStart(2, '0')).join('');
}

/**
 * A placed table's lines `from`..`to`, as the exports draw them: the column header (not for a
 * Form), group bands, rows, group and grand totals, or a Form's records, in the report's table
 * style and the table's own look (Table style: font, text size, colours, stripes).
 *
 * The sizes come from the table's metrics, the same the exports and the page split use, set on
 * the table as CSS properties (builder.css scales them with the page). `width`: the table's
 * width in points; given, the columns get the exports' widths and every text is cut to what the
 * exports print (one line in a cell, two in a column header), so the preview shows the same words.
 */
export function gridPreview(grid: TableGrid, from: number, to: number, report: { brand: string; theme?: ReportThemeId; width?: number }): HTMLElement {
  const theme = themeOf(report.theme);
  const look = tableLook(grid.style, theme, report.brand);
  const m = grid.metrics;
  const ink = brandTextColor(report.brand);
  const wrap = document.createElement('div');
  wrap.className = 'table-wrap';
  const table = document.createElement('table');
  table.className = `preview pgrid${grid.form ? ' form' : ''}${theme.rowLines === 'none' || grid.form ? ' no-lines' : theme.rowLines === 'light' ? ' light-lines' : ''}`;
  table.style.setProperty('--tfs', String(m.fontSize));
  table.style.setProperty('--trow', String(m.rowPt));
  table.style.setProperty('--thead', String(m.headerPt));
  table.style.setProperty('--ttitle', String(m.titleSize));
  table.style.fontFamily = TABLE_FONTS[look.font].css;
  // conditional colours (inline on their cells) and a Form's muted labels (a class) still win;
  // without a colour of its own, the exports' dark grey (not the builder's text colour)
  table.style.color = look.text ?? '#1F2933';
  const cols = grid.weights.length;
  // as the PDF: a cell's padding at the sides (4 pt at 7.5 pt, grown with the text), and each
  // column's text width with that padding taken off
  const padX = 4 * (m.fontSize / 7.5);
  table.style.setProperty('--tpadx', String(padX));
  const widths = report.width ? gridWidths(grid, Math.max(cols, report.width - cols * 2 * padX), m.minColPt) : undefined;
  // a band or a record's title runs across the whole table: one padding a side off
  const textWidth = widths ? (report.width ?? 0) - 2 * padX : 0;
  const fit = (text: string, i: number, bold: boolean) => (widths ? fitText(text, widths[i], m.fontSize, m.charEm, bold) : text);
  // each column: its text width and its padding, so a cell holds exactly the text the PDF prints in it
  const shares = widths ? widths.map((w) => w + 2 * padX) : grid.weights;
  const sum = shares.reduce((a, b) => a + b, 0) || 1;
  const colgroup = document.createElement('colgroup');
  for (const w of shares) {
    const c = document.createElement('col');
    c.style.width = `${(w / sum) * 100}%`;
    colgroup.appendChild(c);
  }
  table.appendChild(colgroup);
  if (grid.headers) {
    const tr = table.createTHead().insertRow();
    grid.headers.forEach((h, i) => {
      const th = document.createElement('th');
      // two lines at most, as the exports' header row is two lines high
      const text = Object.assign(document.createElement('span'), { className: 'th2', textContent: widths ? fitHeader(h, widths[i], m.fontSize, m.charEm) : h });
      th.appendChild(text);
      th.title = h;
      if (grid.numeric[i]) th.className = 'num';
      th.style.color = look.headText;
      if (look.headFill) th.style.background = look.headFill;
      else th.style.borderBottom = `1px solid ${report.brand}`;
      tr.appendChild(th);
    });
  }
  const tbody = table.createTBody();
  for (const l of grid.lines.slice(from, to)) {
    const tr = tbody.insertRow();
    if (l.kind === 'band' || l.kind === 'title') {
      const td = tr.insertCell();
      td.colSpan = cols;
      td.textContent = widths ? fitText(l.text, textWidth, l.kind === 'title' ? m.titleSize : m.fontSize, m.charEm, true) : l.text;
      td.title = l.text;
      tr.className = l.kind;
      td.style.color = l.kind === 'title' && l.style?.color ? l.style.color : ink;
      if (l.kind === 'title') td.style.background = l.style?.fill ?? tintCss(report.brand, 0.93);
      else if (theme.bandFill) td.style.background = tintCss(report.brand, 0.88);
      else td.style.borderBottom = `1px solid ${report.brand}`;
      continue;
    }
    const total = l.role === 'total' || l.role === 'grand';
    tr.className = total ? 'total' : l.stripe && look.stripes ? 'stripe' : '';
    l.cells.forEach((c, i) => {
      const td = tr.insertCell();
      td.textContent = fit(c.text, i, !!c.style?.bold || total);
      td.title = c.text;
      if (c.align === 'right') td.className = 'num';
      if (c.label) td.classList.add('label');
      if (c.style?.color) td.style.color = c.style.color;
      if (c.style?.fill) td.style.background = c.style.fill;
      if (c.style?.bold) td.style.fontWeight = '600';
      if (c.doubleUnderline) td.classList.add('dbl');
    });
  }
  wrap.appendChild(table);
  return wrap;
}
